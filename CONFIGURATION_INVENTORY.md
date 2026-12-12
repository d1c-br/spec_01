# Инвентаризация жёстко заданных параметров «система.xlsm»

Строки отсчитываются от начала файла VBA_Export, включая заголовок выгрузки. Для компонентов без текстовой выгрузки используется нумерация CodeModule редактора VBA. Каждая запись относится к указанной процедуре, а не ко всем изделиям проекта.

## Как читать инвентаризацию

Исходный реестр построен по встроенному коду основной книги. Для обновления по Base 14 установленных компонентов пересверены с текстовой выгрузкой, прошедшей штатную проверку Sync‑Vba. Остальные записи сохранены. В графе «Строка VBA · выгрузки» первым идёт номер в редакторе Excel, вторым — начало выражения в сопоставленном текстовом файле. Для многострочного выражения указан диапазон VBA. Модуль указан над таблицей. Процедуры с несколькими разными параметрами могут входить в разные группы. Текст выражения сохраняет условия, единицы, вызовы и значение по умолчанию в их исходном контексте.

Проверено компонентов: 74. Компоненты, для которых следует использовать координаты редактора VBA: modExporter. Учитывались исполняемые строки и объявления с явным строковым или числовым литералом. Комментарии, типовые границы обхода коллекций и сброс обработчика ошибок опущены. Это статический перечень. Вычисляемое значение во время работы может отличаться от исходной предустановки.

## Решения, которые влияют на переход к справочникам

1. **Колонки каталогов.** CatalogFields и CatalogData сопоставляют поля по заголовкам. Числа в BVal, SprVal и TypeField обращаются к внутреннему массиву. В UseBase позиции 8 и 7 дают файл и таблицу. Поле листа при поиске не используется. В трубных каталогах площадь и объём вычисляются, а НД_ТТ сварной трубы читается по одноимённому заголовку.
2. **Типы и отчёты.** OpenByType назначает форму, NonstandardGroup определяет группу изделия, NonstandardReportSection сводит 15 групп к шести разделам СО. Это три разных соответствия. В ValveSortPriority порядок для VALVE равен 9/7/1/2, для VALVE_M — 10/10/3/4, для GATE_VALVE_FL — 11/8/5/6 в порядке режимов управления, CHECK_VALVE_F получает 12. Сохранить ничьи и последующие ключи сортировки.
3. **Уставки и запреты.** frmPipeAllowance открывается со значением 10 и предлагает 3,8, 10 и 0 %. Предустановки можно хранить отдельно от проверки неотрицательности. ValveDriveMass запрещает редуктор при DN < 150 либо коде VALVE_M. Обсуждать следует всё условие вместе с проверкой положительной каталожной массы.
4. **Инженерные числа.** Расходы грунта, эмали, битума, ленты, обёртки и абразива заданы в modAKZConfig. Для переноса нужны единица, основание, версия технологии и дата действия. Минимум площади 0,01 применяется к ненулевому итогу. В TrialStrengthFormula минимум 0,2 и множители 1,43 и 1,25 образуют одно правило выбора давления. В ProfileStress пары 1,5/2,4, 1,5/3 и 1,3/3 проверяют допустимость профиля. Вынос одного числа без условий изменит методику.
5. **Тексты и форматы.** Поля маски изделия и нормативные фрагменты допускают справочное хранение. Разделители служебных ключей, теги Word, имена контролов, значения перечислений Office и математические константы сохраняют программный контракт. Коэффициент 1,5 в STAMP_SIGNATURE_SCALE относится к оформлению подписи и не связан с коэффициентом допускаемых напряжений.

**Обновление по Base.** Добавлены схемы заголовков и форматы ключей, совместимость с прежним путём, семантика тире, точный поиск DN по D, каталожный R отвода и нормы комплектности опор. Количество упоров и формулы геометрии относятся к инженерным решениям. Схемы полей, проверка ключа и идентификаторы таблиц относятся к программному договору.

## Указатель по инженерным решениям

| Что нужно изменить | Где искать в реестре | Граница решения |
|---|---|---|
| Подключение типа и исключения из обработки | modEngine.OpenByType, modRecognize.RecognizeAndWrite, modLayoutWelds.WeldedType, modTestPressure.IsPipeCode | Назначение формы можно описать в профиле. Участие в расчёте давления или стыков согласуется отдельно. |
| Столбцы и фильтры | modDB.UseBase, modEngineLists.FillTypes, modEngineFittings.FittingValues, modEngineFlanges.FlangeValues | Хранить соответствие на уровне конкретной именованной таблицы. Фильтры по суффиксам и префиксам проверить на новых кодах. |
| Умолчания и допустимые значения | frmPipeAllowance.UserForm_Initialize и btn…_Click, frmFlange, modLayoutFormat.SetListDV, modValveMass.ValveDriveMass | Разделить первоначальное значение, разрешённый перечень и условие доступности. |
| Обозначение и НД | modEngine.BuildFromDict, modEnginePipes.PipeDes, modEngineValves.ValveDes, modRecognize.RecognizeAndWrite, modAKZConfig.AKZLineDefinition | Хранить отображаемый текст и синонимы разбора раздельно. Ссылку на НД указывать вместе с областью применения. |
| Порядок и категория | modSort.FillElementSortKey, FillSupportOrder, ValveSortPriority, modTemp.NonstandardGroup и NonstandardReportSection | Номер категории СО, группа и приоритет внутри неё имеют разный смысл. |
| Коэффициенты и пороги | modLayoutPressure.TrialStrengthFormula, modTestPressure.ProfileStress, modCategory.CategoryGOST / CategoryTRTS, modAKZConfig, modAKZ.NormalizeAKZArea | Граничное равенство, единицы и порядок округления должны входить в утверждённое правило. |

**Ссылки на нормативы, присутствующие только в пояснениях.** В заголовке modTestPressure, строки выгрузки 6–8, указаны ГОСТ 32569-2013 (пункты 4.8, 13.2.1, 13.2.5), ГОСТ 32388-2013 (пункты 5.3.1–5.3.2) и оговорка о п. 13.2.3. Это происхождение методики, а не значения, которые макрос читает из ячеек. Для справочной версии требуется инженерное обсуждение. Условия в ProfileStress следует сопоставлять с этими ссылками.

## 1. Целесообразно перенести в справочники

### frmBlindFl

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 11 · 14 | Me.Caption = TypeField("BLIND_FL", 2) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 12 · 15 | Me.lblGost.Caption = TypeField("BLIND_FL", 4) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 15 · 18 | Me.cboGrK.AddItem "I": Me.cboGrK.AddItem "II": Me.cboGrK.AddItem "III" | Допустимый вариант выбора в Me.cboGrK |
| ShowFor | 16 · 19 | Me.cboGrK.AddItem "IV": Me.cboGrK.AddItem "V" | Допустимый вариант выбора в Me.cboGrK |
| ShowFor | 17 · 20 | FillList Me.cboDN, BaseValues("BLIND_FL", 1, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RefillPN | 51 · 54 | FillList Me.cboPN, BaseValues("BLIND_FL", 2, 1, CDbl(Me.cboDN.value), 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RefillPN | 53 · 56 | FillList Me.cboPN, BaseValues("BLIND_FL", 2, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RefillBlindSurfaces | 66 · 69 | For Each surface In BaseValues("BLIND_FL", 4, 1, CDbl(Me.cboDN.value), 2, CDbl(Me.cboPN.value)) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmBlindInt

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 11 · 14 | Me.Caption = TypeField("BLIND_INT", 2) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 12 · 15 | Me.lblGost.Caption = TypeField("BLIND_INT", 4) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 15 · 18 | Me.cboTyp.AddItem "1" | Допустимый вариант выбора в Me.cboTyp |
| ShowFor | 16 · 19 | Me.cboTyp.AddItem "2" | Допустимый вариант выбора в Me.cboTyp |
| ShowFor | 20 · 23 | If InStr(execStr, "хвостовик") &gt; 0 Then Me.optTail.value = True Else Me.optTurn.value = True | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| RefillDN | 55 · 58 | FillList Me.cboDN, BaseValues("BLIND_INT", 3, 1, CLng(Me.cboTyp.value), 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RefillPN | 66 · 69 | FillList Me.cboPN, BaseValues("BLIND_INT", 4, 1, CLng(Me.cboTyp.value), 3, CDbl(Me.cboDN.value)) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmBoss

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 12 · 15 | FillList Me.cboExec, BaseValues("BOSS", 2, 1, 1, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ShowFor | 16 · 19 | If CStr(ws.Cells(r, col("Тип")).Value2) = "BOSS" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| LoadBossThreads | 43 · 46 | For Each bossThread In BaseValues("BOSS", 3, 1, 1, 2, Me.cboExec.value) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| LoadBossLengths | 51 · 54 | FillList Me.cboLength, BaseValues("BOSS", 4, 2, Me.cboExec.value, 3, Me.cboThread.value) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmCap

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 11 · 14 | Me.Caption = TypeField("CAP", 2) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 12 · 15 | Me.lblGost.Caption = TypeField("CAP", 4) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 14 · 17 | FillList Me.cboD, BaseValues("CAP", 2, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ShowFor | 22 · 25 | Me.chkPodk.value = (CStr(ws.Cells(r, col("Подк")).value) = "П") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| RefillT | 50 · 53 | FillList Me.cboT, BaseValues("CAP", 3, 2, CDbl(Me.cboD.value), 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RefillT | 52 · 55 | FillList Me.cboT, BaseValues("CAP", 3, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmElbow

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | Me.Caption = TypeField(mCode, 2) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 14 · 17 | Me.lblND.Caption = TypeField(mCode, 4) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 16 · 19 | FillList Me.cboD, BaseValues(mCode, 2, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ShowFor | 26 · 29 | Me.chkPodk.value = (CStr(ws.Cells(r, col("Подк")).value) = "П") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| RefillS | 54 · 57 | FillList Me.cboS, BaseValues(mCode, 3, 2, CDbl(Me.cboD.value), 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RefillS | 56 · 59 | FillList Me.cboS, BaseValues(mCode, 3, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmFlange

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 11 · 14 | Me.Caption = TypeField("FLANGE", 2) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 12 · 15 | Me.lblGost.Caption = TypeField("FLANGE", 4) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 15 · 18 | Me.cboGrK.AddItem "I" | Допустимый вариант выбора в Me.cboGrK |
| ShowFor | 16 · 19 | Me.cboGrK.AddItem "II" | Допустимый вариант выбора в Me.cboGrK |
| ShowFor | 17 · 20 | Me.cboGrK.AddItem "III" | Допустимый вариант выбора в Me.cboGrK |
| ShowFor | 18 · 21 | Me.cboGrK.AddItem "IV" | Допустимый вариант выбора в Me.cboGrK |
| ShowFor | 19 · 22 | Me.cboGrK.AddItem "V" | Допустимый вариант выбора в Me.cboGrK |
| ShowFor | 21 · 24 | Me.cboUpl.AddItem "B" | Допустимый вариант выбора в Me.cboUpl |
| ShowFor | 22 · 25 | Me.cboUpl.AddItem "E" | Допустимый вариант выбора в Me.cboUpl |
| ShowFor | 23 · 26 | Me.cboUpl.AddItem "F" | Допустимый вариант выбора в Me.cboUpl |
| ShowFor | 24 · 27 | FillList Me.cboDN, FlangeValues(1, Empty, Empty, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ShowFor | 30 · 33 | If savedTyp = "01" Then Me.opt01.value = True Else Me.opt11.value = True | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| RefillPN | 65 · 68 | FillList Me.cboPN, FlangeValues(2, CDbl(Me.cboDN.value), Empty, CurTyp) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RefillPN | 67 · 70 | FillList Me.cboPN, FlangeValues(2, Empty, Empty, CurTyp) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmNonstandard

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 12 · 15 | Me.txtName.value = CStr(ws.Cells(r, col("Наименование")).Value2) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 13 · 16 | Me.txtUnit.value = CStr(ws.Cells(r, col("Ед.изм.")).Value2) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |

### frmPipe

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | Me.Caption = TypeField(mCode, 2) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 14 · 17 | Me.lblND1.Caption = TypeField(mCode, 4) & " /" | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 15 · 18 | Me.lblND2.Caption = TypeField(mCode, 5) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 18 · 21 | FillList Me.cboD, BaseValues(mCode, 1, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RefillGroups | 36 · 39 | Case "PIPE_SMLS_CD": allowed = "&#124;Б&#124;В&#124;Г&#124;Д&#124;Е&#124;" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefillGroups | 37 · 40 | Case "PIPE_WELD": allowed = "&#124;А&#124;Б&#124;В&#124;Д&#124;" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefillGroups | 42 · 45 | g = Trim$(CStr(SprVal("tGroups", r, 1))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| RefillGroups | 44 · 47 | If InStr(allowed, "&#124;" & g & "&#124;") &gt; 0 Then Me.cboGroup.AddItem g | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefillS | 68 · 71 | FillList Me.cboS, BaseValues(mCode, 2, 1, CDbl(Me.cboD.value), 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmPipeAllowance

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| UserForm_Initialize | 15 · 18 | txtPercent.value = "10" | Значение поля запаса труб при открытии или выборе кнопки |
| btnIntershop_Click | 20 · 23 | txtPercent.value = "3,8" | Значение поля запаса труб при открытии или выборе кнопки |
| btnInshop_Click | 24 · 27 | txtPercent.value = "10" | Значение поля запаса труб при открытии или выборе кнопки |
| btnZero_Click | 28 · 31 | txtPercent.value = "0" | Значение поля запаса труб при открытии или выборе кнопки |
| UpdatePresetHighlight | 38 · 41 | HighlightPreset btnIntershop, valid And value = 3.8 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| UpdatePresetHighlight | 39 · 42 | HighlightPreset btnInshop, valid And value = 10 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| UpdatePresetHighlight | 40 · 43 | HighlightPreset btnZero, valid And value = 0 And Len(Trim$(txtPercent.value)) &gt; 0 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |

### frmSection

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| UpdateHeightCaption | 38 · 41 | captionText = IIf(Me.chkDemolition.value, "Высота демонтажа", "Высота монтажа") | Лексика обозначения, подстановка или условие разбора |
| UpdateHeightCaption | 41 · 44 | If Len(savedHeight) &gt; 0 Then captionText = captionText & " (" & savedHeight & ")" | Лексика обозначения, подстановка или условие разбора |
| ShowFor | 63 · 66 | Me.txtMark.value = HintToEmpty(CStr(ws.Cells(s, 1).value)) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 64 · 67 | Me.txtProduct.value = HintToEmpty(CStr(ws.Cells(s, 2).value)) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 65 · 68 | Me.txtStart.value = HintToEmpty(CStr(ws.Cells(s + 1, 2).value)) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 66 · 69 | Me.txtEnd.value = HintToEmpty(CStr(ws.Cells(s + 2, 2).value)) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 67 · 70 | Me.txtTw.value = NumStr(ws.Cells(s, 4).value) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 68 · 71 | Me.txtTd.value = NumStr(ws.Cells(s + 1, 4).value) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 69 · 72 | Me.txtPw.value = NumStr(ws.Cells(s + 2, 4).value) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 70 · 73 | Me.txtPd.value = NumStr(ws.Cells(s + 3, 4).value) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| PutSectionText | 138 · 141 | fieldCell.Value2 = "'" & fieldText | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| HintToEmpty | 156 · 159 | Case "Участок", "Наименование потока", "Введите начало участка", "Введите конец участка" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| UpdatePLabels | 175 · 178 | vacuumMode = (Me.cboState.value = "вакуум") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| UpdatePLabels | 178 · 181 | tightOk = (Me.cboTightMed.value = "пневм.") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| btnOK_Click | 302 · 305 | ws.Cells(s + 3, 8).value = Me.cboHeight.value | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| btnOK_Click | 317 · 320 | ws.Cells(s + 2, 5).value = Me.cboTestMed.value | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| btnOK_Click | 321 · 324 | If Me.cboTightMed.value = "пневм." Then ws.Cells(s + 2, 7).value = "пневм." Else ClearCell ws.Cells(s + 2, 7) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |

### frmSettings

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| UserForm_Initialize | 7 · 10 | Me.txtBases.value = CStr(Лист3.Range("B1").Value2) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| UserForm_Initialize | 8 · 11 | Me.txtTemplates.value = CStr(Лист3.Range("B2").Value2) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| UserForm_Initialize | 9 · 12 | Me.txtSignatures.value = CStr(Лист3.Range("B3").Value2) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| UserForm_Initialize | 18 · 21 | Me.mpSettings.value = 0 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| BrowseSettingsFolder | 46 · 49 | If .show = -1 Then pathField.value = .SelectedItems(1) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| btnSave_Click | 55 · 58 | labels = Array("Справочные базы", "Шаблоны документов", "Изображения подписей") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefreshSettingsPreview | 135–142 · 138 | sample = "Задвижка клиновая фланцевая DN 150 PN 4 МПа." & vbLf & "Тип управления – ручное через редуктор." & vbLf & "Класс герметичности А по ГОСТ 9544-2015." & vbLf & "Температура рабочей среды – до +250 °С." & vbLf & "Материал корпуса – сталь 20." & vbLf & "Климатическое исполнение УХЛ1 по ГОСТ 15150-69." & vbLf & "Рабочая среда – вода перегретая." & vbLf & "Уплотнительные поверхности фланцев – E и F." | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |

### frmSupportHB

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | Me.cboSteel.AddItem "20" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 14 · 17 | Me.cboSteel.AddItem "09Г2С" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 15 · 18 | Me.cboSteel.AddItem "ВСт3пс" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 16 · 19 | FillList Me.cboD, BaseValues("SUP_HB", 1, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RefillExec | 52 · 55 | execs = Array("А", "Б", "В", "Г") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefillExec | 54 · 57 | If BaseValues("SUP_HB", 3, 1, dVal, 3, execs(i)).count &gt; 0 Then Me.cboExec.AddItem execs(i) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmSupportKH

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | Me.cboSteel.AddItem "20" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 14 · 17 | Me.cboSteel.AddItem "09Г2С" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 15 · 18 | Me.cboSteel.AddItem "ВСт3пс" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 16 · 19 | FillList Me.cboD, BaseValues("SUP_KH", 1, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ShowFor | 26 · 29 | Me.chkWaste.value = (Right$(execStr, 1) = "в") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 28 · 31 | Me.chkWelded.value = (InStr(execStr, "С") &gt; 0) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| RefillExec | 59 · 62 | execs = Array("А11", "А12", "А13", "А21", "А22", "А23") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefillExec | 61 · 64 | If BaseValues("SUP_KH", 3, 1, dVal, 3, execs(i)).count &gt; 0 Then Me.cboExec.AddItem execs(i) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmSupportKP

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | Me.cboSteel.AddItem "20" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 14 · 17 | Me.cboSteel.AddItem "09Г2С" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 15 · 18 | Me.cboSteel.AddItem "ВСт3пс" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 16 · 19 | FillList Me.cboD, BaseValues("SUP_KP", 1, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ShowFor | 24 · 27 | Me.chkWaste.value = (Right$(execStr, 1) = "в") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 26 · 29 | Me.chkWelded.value = (InStr(execStr, "С") &gt; 0) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| RefillExec | 57 · 60 | execs = Array("А11", "А12", "А13", "А21", "А22", "А23", "Б12", "Б13", "Б22", "Б23") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefillExec | 59 · 62 | If BaseValues("SUP_KP", 3, 1, dVal, 3, execs(i)).count &gt; 0 Then Me.cboExec.AddItem execs(i) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmSupportTO

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | Me.cboSteel.AddItem "20" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 14 · 17 | Me.cboSteel.AddItem "09Г2С" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 15 · 18 | Me.cboSteel.AddItem "ВСт3пс" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 16 · 19 | FillList Me.cboD, BaseValues("SUP_TO", 1, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ShowFor | 18 · 21 | Me.cboExec.AddItem "А1" | Допустимый вариант выбора в Me.cboExec |
| ShowFor | 19 · 22 | Me.cboExec.AddItem "А2" | Допустимый вариант выбора в Me.cboExec |

### frmSupportVP

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | Me.cboSteel.AddItem "20" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 14 · 17 | Me.cboSteel.AddItem "09Г2С" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 15 · 18 | Me.cboSteel.AddItem "ВСт3пс" | Допустимый вариант выбора в Me.cboSteel |
| ShowFor | 16 · 19 | FillList Me.cboD, BaseValues("SUP_VP", 1, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RefillExec | 60 · 63 | execs = Array("А1", "А2", "Б1", "Б2") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefillExec | 62 · 65 | If BaseValues("SUP_VP", 3, 1, dVal, 3, execs(i)).count &gt; 0 Then Me.cboExec.AddItem execs(i) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmTee

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 12 · 15 | Me.Caption = TypeField("TEE", 2) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 13 · 16 | Me.lblGost.Caption = TypeField("TEE", 4) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 17 · 20 | If storedType = "TEE" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ShowFor | 18–19 · 21 | saved = Array(ws.Cells(r, col("D")).Value2, ws.Cells(r, col("S")).Value2, ws.Cells(r, col("D2")).Value2, ws.Cells(r, col("S2")).Value2) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ShowFor | 22 · 25 | Me.chkPodk.value = (storedType &lt;&gt; "TEE" Or CStr(ws.Cells(r, col("Подк")).Value2) = "П") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 25 · 28 | Me.optReducing.value = (CDbl(saved(2)) &gt; 0 And CDbl(saved(2)) &lt;&gt; CDbl(saved(0))) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 32–33 · 35 | If storedType = "TEE" And Not Me.btnOK.Enabled Then Me.lblPreview.Caption = "Сохранённое сочетание недоступно. Уточните параметры по базе." | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefreshSizes | 58–59 · 61 | Set choices = FittingValues("TEE", i + 1, selectedSizes(0), selectedSizes(1), selectedSizes(2), selectedSizes(3), fittingMode) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmTrans

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 16 · 19 | Me.Caption = TypeField("TRANS", 2) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 17 · 20 | Me.lblGost.Caption = TypeField("TRANS", 4) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 21 · 24 | If storedType = "TRANS" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ShowFor | 22–24 · 25 | saved = Array(ws.Cells(r, col("D")).Value2, ws.Cells(r, col("S")).Value2, ws.Cells(r, col("D2")).Value2, ws.Cells(r, col("S2")).Value2, ws.Cells(r, col("Длина")).Value2) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ShowFor | 27 · 30 | Me.chkPodk.value = (storedType &lt;&gt; "TRANS" Or CStr(ws.Cells(r, col("Подк")).Value2) = "П") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 29 · 32 | Me.cboExec.AddItem "К" | Допустимый вариант выбора в Me.cboExec |
| ShowFor | 30 · 33 | Me.cboExec.AddItem "Э" | Допустимый вариант выбора в Me.cboExec |
| ShowFor | 42–43 · 45 | If storedType = "TRANS" And Not Me.btnOK.Enabled Then Me.lblPreview.Caption = "Сохранённое сочетание недоступно. Уточните параметры по базе." | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefreshSizes | 70–71 · 73 | Set choices = FittingValues("TRANS", IIf(i = 4, 6, i + 1), selectedSizes(0), selectedSizes(1), selectedSizes(2), selectedSizes(3), fittingMode) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |

### frmTypePick

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| GroupOfRow | 33 · 36 | g = Trim$(CStr(SprVal("tTypes", r, 11))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| OrderOfRow | 39 · 42 | If IsNumeric(SprVal("tTypes", r, 10)) Then OrderOfRow = CDbl(SprVal("tTypes", r, 10)) Else OrderOfRow = 9999 | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| GroupOf | 45 · 48 | If Trim$(CStr(SprVal("tTypes", r, 1))) = code Then GroupOf = GroupOfRow(r): Exit Function | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FillGroups | 56 · 59 | c = Trim$(CStr(SprVal("tTypes", r, 1))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FillItems | 98 · 101 | c = Trim$(CStr(SprVal("tTypes", r, 1))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FillItems | 102 · 105 | names(n) = CStr(SprVal("tTypes", r, 2)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |

### frmValve

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 16 · 19 | Me.Caption = TypeField(mCode, 2) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 18 · 21 | Me.cboKorp.AddItem "сталь 20" | Допустимый вариант выбора в Me.cboKorp |
| ShowFor | 19 · 22 | Me.cboKorp.AddItem "сталь 20Л" | Допустимый вариант выбора в Me.cboKorp |
| ShowFor | 20 · 23 | Me.cboKorp.AddItem "сталь 09Г2С" | Допустимый вариант выбора в Me.cboKorp |
| ShowFor | 21 · 24 | Me.cboKorp.AddItem "нерж. сталь" | Допустимый вариант выбора в Me.cboKorp |
| ShowFor | 23 · 26 | Me.cboKlim.AddItem "У1" | Допустимый вариант выбора в Me.cboKlim |
| ShowFor | 24 · 27 | Me.cboKlim.AddItem "УХЛ" | Допустимый вариант выбора в Me.cboKlim |
| ShowFor | 27 · 30 | klasses = Array("A", "AA", "B", "C", "CC", "D", "E", "EE", "F", "G") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ShowFor | 32 · 35 | Me.cboUpl.AddItem "B-B" | Допустимый вариант выбора в Me.cboUpl |
| ShowFor | 33 · 36 | Me.cboUpl.AddItem "E-F" | Допустимый вариант выбора в Me.cboUpl |
| ShowFor | 35 · 38 | Me.cboZPExec.AddItem "Поворотная заглушка" | Допустимый вариант выбора в Me.cboZPExec |
| ShowFor | 36 · 39 | Me.cboZPExec.AddItem "Заглушка с хвостовиком" | Допустимый вариант выбора в Me.cboZPExec |
| ShowFor | 38 · 41 | Me.cboOFTyp.AddItem "11" | Допустимый вариант выбора в Me.cboOFTyp |
| ShowFor | 39 · 42 | Me.cboOFTyp.AddItem "01" | Допустимый вариант выбора в Me.cboOFTyp |
| ShowFor | 41 · 44 | Me.cboPRTyp.AddItem "СНП" | Допустимый вариант выбора в Me.cboPRTyp |
| ShowFor | 42 · 45 | Me.cboPRTyp.AddItem "ПОН" | Допустимый вариант выбора в Me.cboPRTyp |
| ShowFor | 45 · 48 | FillList Me.cboDN, BaseValues(mCode, 2, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ShowFor | 54 · 57 | Me.txtTFrom.value = p(1) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 55 · 58 | Me.txtTTo.value = p(2) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 58 · 61 | Me.txtSred.value = p(5) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 60 · 63 | Me.chkZP.value = (p(7) = "1") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 63 · 66 | Me.chkZF.value = (p(10) = "1") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 66 · 69 | Me.chkOF.value = (p(12) = "1") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 68 · 71 | Me.chkPR.value = (p(14) = "1") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 70 · 73 | Me.chkSH.value = (p(16) = "1") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 71 · 74 | Me.chkG.value = (p(17) = "1") | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 79 · 82 | If mCode = "CHECK_VALVE_F" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| SetDefaults | 113 · 116 | Me.txtTFrom.value = "" | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| SetDefaults | 114 · 117 | Me.txtTTo.value = "" | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| SetDefaults | 115 · 118 | Me.txtSred.value = "" | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| RefillPN | 138 · 141 | FillList Me.cboPN, BaseValues(mCode, 3, 2, CDbl(Me.cboDN.value), 0, Empty), True | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| UpdateBlindSurfaceControl | 163 · 166 | .AddItem "E" | Допустимый вариант выбора в |
| UpdateBlindSurfaceControl | 164 · 167 | .AddItem "F" | Допустимый вариант выбора в |
| UpdateVisibility | 189 · 192 | If mCode = "CHECK_VALVE_F" Then GoTo companionFlanges | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefillOFTyp | 237 · 240 | Me.cboOFTyp.AddItem "11" | Допустимый вариант выбора в Me.cboOFTyp |
| RefillOFTyp | 239 · 242 | Me.cboOFTyp.AddItem "01" | Допустимый вариант выбора в Me.cboOFTyp |
| UpdateDriveForSize | 278 · 281 | If mCode &lt;&gt; "CHECK_VALVE_F" Then UpdateValveDriveControls Me, mCode, ValveFormDrive(Me) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| btnOK_Click | 424 · 427 | If Me.cboUpl.value = "E-F" Then | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| btnOK_Click | 442 · 445 | If mCode = "CHECK_VALVE_F" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### frmValveM

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 12 · 15 | Me.Caption = TypeField("VALVE_M", 2) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ShowFor | 14 · 17 | Me.cboKorp.AddItem "сталь 20" | Допустимый вариант выбора в Me.cboKorp |
| ShowFor | 15 · 18 | Me.cboKorp.AddItem "сталь 20Л" | Допустимый вариант выбора в Me.cboKorp |
| ShowFor | 16 · 19 | Me.cboKorp.AddItem "сталь 09Г2С" | Допустимый вариант выбора в Me.cboKorp |
| ShowFor | 17 · 20 | Me.cboKorp.AddItem "нерж. сталь" | Допустимый вариант выбора в Me.cboKorp |
| ShowFor | 19 · 22 | Me.cboKlim.AddItem "У1" | Допустимый вариант выбора в Me.cboKlim |
| ShowFor | 20 · 23 | Me.cboKlim.AddItem "УХЛ" | Допустимый вариант выбора в Me.cboKlim |
| ShowFor | 23 · 26 | klasses = Array("A", "AA", "B", "C", "CC", "D", "E", "EE", "F", "G") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ShowFor | 28 · 31 | Me.cboJoin.AddItem "резьбовой" | Допустимый вариант выбора в Me.cboJoin |
| ShowFor | 29 · 32 | Me.cboJoin.AddItem "под приварку" | Допустимый вариант выбора в Me.cboJoin |
| ShowFor | 31 · 34 | Me.cboThreadDir.AddItem "внутренняя" | Допустимый вариант выбора в Me.cboThreadDir |
| ShowFor | 32 · 35 | Me.cboThreadDir.AddItem "наружная" | Допустимый вариант выбора в Me.cboThreadDir |
| ShowFor | 33 · 36 | FillList Me.cboDN, BaseValues("VALVE_M", 2, 0, Empty, 0, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ShowFor | 42 · 45 | Me.txtTFrom.value = p(1) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 43 · 46 | Me.txtTTo.value = p(2) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 46 · 49 | Me.txtSred.value = p(5) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 49 · 52 | Me.txtThread.value = p(7) | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| ShowFor | 53 · 56 | Me.txtThread.value = "" | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| SetDefaults | 82 · 85 | Me.txtTFrom.value = "" | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| SetDefaults | 83 · 86 | Me.txtTTo.value = "" | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| SetDefaults | 84 · 87 | Me.txtSred.value = "" | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| SetDefaults | 85 · 88 | Me.txtThread.value = "" | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| RefillPN | 122 · 125 | FillList Me.cboPN, BaseValues("VALVE_M", 3, 2, CDbl(Me.cboDN.value), 0, Empty), True | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| txtBaseMass_Change | 186 · 189 | If Not mLoading Then modValveMass.MassEdited Me, "VALVE_M", 0 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| txtDriveMass_Change | 194 · 197 | If Not mLoading Then modValveMass.MassEdited Me, "VALVE_M", 1 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| txtTotalMass_Change | 202 · 205 | If Not mLoading Then modValveMass.MassEdited Me, "VALVE_M", 2 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| btnOK_Click | 229 · 232 | If Me.cboJoin.value = "резьбовой" And Len(Trim$(Me.txtThread.value)) = 0 Then | Начальное либо назначаемое формой значение — выносить при зависимости от типа |

### modAKZConfig

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| AKZLineDefinition | 33 · 36 | Case 43: AKZLineDefinition = Array("Антикоррозионное покрытие наружной поверхности футляров для подземной прокладки трубопроводов согласно конструкции 5 таблицы Ж.1 по ГОСТ 9.602-2016:", "м2", "") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 34 · 37 | Case 44: AKZLineDefinition = Array("– грунтовка битумно-полимерная;", "л", "ГОСТ 30693-2000") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 37 · 40 | Case 48: AKZLineDefinition = Array("Купершлак", "т", "") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |

### modBuilder

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Собрать_frmTee | 150 · 153 | comp.Properties("Width").value = 560 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmTee | 151 · 154 | comp.Properties("Height").value = 200 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSection | 183 · 186 | comp.Properties("Width").value = 876 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSection | 184 · 187 | comp.Properties("Height").value = 254 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSection | 185 · 188 | comp.Properties("BackColor").value = vbButtonFace | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmTrans | 268 · 271 | comp.Properties("Width").value = 560 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmTrans | 269 · 272 | comp.Properties("Height").value = 200 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportPick | 307 · 310 | comp.Properties("Width").value = 260 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportPick | 308 · 311 | comp.Properties("Height").value = 120 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportTO | 320 · 323 | comp.Properties("Width").value = 340 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportTO | 321 · 324 | comp.Properties("Height").value = 250 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportVP | 343 · 346 | comp.Properties("Width").value = 340 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportVP | 344 · 347 | comp.Properties("Height").value = 250 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportHB | 366 · 369 | comp.Properties("Width").value = 340 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportHB | 367 · 370 | comp.Properties("Height").value = 230 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportKP | 387 · 390 | comp.Properties("Width").value = 360 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportKP | 388 · 391 | comp.Properties("Height").value = 290 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportKH | 411 · 414 | comp.Properties("Width").value = 360 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSupportKH | 412 · 415 | comp.Properties("Height").value = 310 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmFlange | 445 · 448 | comp.Properties("Width").value = 560 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmFlange | 446 · 449 | comp.Properties("Height").value = 170 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmCap | 472 · 475 | comp.Properties("Width").value = 480 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmCap | 473 · 476 | comp.Properties("Height").value = 190 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmBlindFl | 492 · 495 | comp.Properties("Width").value = 560 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmBlindFl | 493 · 496 | comp.Properties("Height").value = 185 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmBlindInt | 517 · 520 | comp.Properties("Width").value = 520 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmBlindInt | 518 · 521 | comp.Properties("Height").value = 190 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmPipe | 540 · 543 | comp.Properties("Width").value = 560 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmPipe | 541 · 544 | comp.Properties("Height").value = 180 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmPipePick | 561 · 564 | comp.Properties("Width").value = 300 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmPipePick | 562 · 565 | comp.Properties("Height").value = 120 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmTypePick | 581 · 584 | comp.Properties("Width").value = 560 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmTypePick | 582 · 585 | comp.Properties("Height").value = 290 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmValve | 598 · 601 | comp.Properties("Width").value = 520 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmValve | 599 · 602 | comp.Properties("Height").value = 560 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmValveM | 651 · 654 | comp.Properties("Width").value = 400 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmValveM | 652 · 655 | comp.Properties("Height").value = 270 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| BuildValveMassFrame | 705–706 · 708 | labelCaption = Choose(massIndex + 1, "Масса арматуры с комплектностью, без привода, кг", "Масса привода, кг", "Итоговая масса единицы, кг") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ArrangeValveDriveDesigner | 722 · 725 | comp.Properties("Height").value = quizTop + 76 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSpecFormat | 740 · 743 | comp.Properties("Width").value = 370 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSpecFormat | 741 · 744 | comp.Properties("Height").value = 147 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSettings | 757 · 760 | comp.Properties("Width").value = 486 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSettings | 758 · 761 | comp.Properties("Height").value = 365 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmSettings | 779 · 782 | labelText = Array("Папка справочных баз", "Папка шаблонов документов", "Папка изображений подписей") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| Собрать_frmSettings | 780 · 783 | suffix = Array("Bases", "Templates", "Signatures") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| Собрать_frmExportResult | 840 · 843 | comp.Properties("Width").value = 620 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmExportResult | 841 · 844 | comp.Properties("Height").value = 420 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmNonstandard | 859 · 862 | comp.Properties("Width").value = 510 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmNonstandard | 860 · 863 | comp.Properties("Height").value = 285 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmElbow | 884 · 887 | comp.Properties("Width").value = 520 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmElbow | 885 · 888 | comp.Properties("Height").value = 190 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmExportPick | 907 · 910 | comp.Properties("Width").value = 380 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmExportPick | 908 · 911 | comp.Properties("Height").value = 320 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmBoss | 929 · 932 | bossForm.Properties("Caption").value = "Бобышка по ОСТ 26.260.460-99" | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| Собрать_frmBoss | 930 · 933 | bossForm.Properties("Width").value = 548 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |
| Собрать_frmBoss | 931 · 934 | bossForm.Properties("Height").value = 181 | Начальное либо назначаемое формой значение — выносить при зависимости от типа |

### modCategory

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| LoadDnMap | 298 · 301 | dv = SprVal("tD", r, 1) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| LoadDnMap | 308 · 311 | nv = SprVal("tD", r, 2) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |

### modDB

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| TypeRow | 144 · 147 | s = Trim$(CStr(SprVal("tTypes", r, 1))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| UseBase | 157 · 160 | f = Trim$(CStr(SprVal("tTypes", r, 8))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| UseBase | 158 · 161 | t = Trim$(CStr(SprVal("tTypes", r, 7))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ЗагрузитьБазы | 213 · 216 | sn = Array("tTypes", "tD", "tGroups", "tSteels") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ЗагрузитьБазы | 231 · 234 | code = Trim$(CStr(SprVal("tTypes", r, 1))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ЗагрузитьБазы | 232 · 235 | f = Trim$(CStr(SprVal("tTypes", r, 8))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ПроверитьБазы | 274 · 277 | code = Trim$(CStr(SprVal("tTypes", r, 1))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ПроверитьБазы | 275 · 278 | f = Trim$(CStr(SprVal("tTypes", r, 8))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ПроверитьБазы | 276 · 279 | t = Trim$(CStr(SprVal("tTypes", r, 7))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |

### modEngine

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| BuildFromDict | 36 · 39 | m = TypeField(code, 3) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| BuildFromDict | 52 · 55 | m = Replace(m, "{" & CStr(k) & "}", CStr(tk(k))) | Лексика обозначения, подстановка или условие разбора |
| BuildDes | 60 · 63 | Set tk = CreateObject("Scripting.Dictionary") | Лексика обозначения, подстановка или условие разбора |
| BuildDes | 61 · 64 | tk("D") = NumTxt(d): tk("S") = NumTxt(s): tk("GRP") = grp: tk("ST") = st | Лексика обозначения, подстановка или условие разбора |
| ClearPosParams | 71–74 · 74 | nm = Array("Тип", "D", "S", "Угол", "D2", "S2", "DN", "PN", "ТипФ", "Ряд", "Исполн", "ГрК", "Группа", "Сталь", "Сталь2", "ТипО", "Высота", "КлючБазы", "КлючПозиции", "Площадь", "Объём", "Длина", "ПарамАрм", "DNсорт", "ПорядокГруппы", "Масса 1 ед", "Статус", "Подк") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| OpenByType | 85 · 88 | Case "VALVE": frmValve.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 86 · 89 | Case "GATE_VALVE_FL": frmValve.ShowFor tgt, "GATE_VALVE_FL" | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 87 · 90 | Case "CHECK_VALVE_F" | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 92 · 95 | Case "VALVE_M" | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 97 · 100 | Case "PIPE_SMLS": frmPipe.ShowFor tgt, "PIPE_SMLS" | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 98 · 101 | Case "PIPE_SMLS_CD": frmPipe.ShowFor tgt, "PIPE_SMLS_CD" | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 99 · 102 | Case "PIPE_WELD": frmPipe.ShowFor tgt, "PIPE_WELD" | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 100 · 103 | Case "SUP_VP": frmSupportVP.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 101 · 104 | Case "SUP_TO": frmSupportTO.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 102 · 105 | Case "SUP_HB": frmSupportHB.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 103 · 106 | Case "SUP_KP": frmSupportKP.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 104 · 107 | Case "SUP_KH": frmSupportKH.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 105 · 108 | Case "ELBOW": frmElbow.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 106 · 109 | Case "ELBOW_1DN": frmElbow.ShowFor tgt, "ELBOW_1DN" | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 107 · 110 | Case "TEE": frmTee.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 108 · 111 | Case "TRANS": frmTrans.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 109 · 112 | Case "FLANGE": frmFlange.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 110 · 113 | Case "CAP": frmCap.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 111 · 114 | Case "BLIND_FL": frmBlindFl.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 112 · 115 | Case "BLIND_INT": frmBlindInt.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| OpenByType | 113 · 116 | Case "BOSS": frmBoss.ShowFor tgt | Код изделия → зарегистрированный обработчик формы |
| CharCodes | 135 · 138 | msg = msg & AscW(Mid$(s, i)) & " " | Лексика обозначения, подстановка или условие разбора |
| ДиагностикаКода | 143 · 146 | c = CStr(SprVal("tTypes", r, 1)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| BlindFlRow | 160 · 163 | If Len(surfaceCode) = 0 Or CStr(BVal(r, 4)) = surfaceCode Then | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| BlindIntExists | 174–176 · 177 | If CStr(BVal(r, 1)) = "1" And CStr(BVal(r, 2)) = execStr And Abs(BNum(r, 3, "tBlinds_Int") - dn) &lt; 0.001 And Abs(BNum(r, 4, "tBlinds_Int") - pn) &lt; 0.001 Then | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| BlindFlExists | 189–191 · 192 | If Abs(BNum(r, 1, "tBlindsFl") - dn) &lt; 0.001 And Abs(BNum(r, 2, "tBlindsFl") - pn) &lt; 0.001 And CStr(BVal(r, 3)) = "1" Then | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FlangeExists | 206–208 · 209 | If Abs(BNum(r, 1, "tFlanges") - dn) &lt; 0.001 And Abs(BNum(r, 2, "tFlanges") - pn) &lt; 0.001 And CStr(BVal(r, 3)) = typ And CStr(BVal(r, 4)) = u Then | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ClearTechParams | 219–222 · 222 | nm = Array("Тип", "D", "S", "Угол", "D2", "S2", "DN", "PN", "ТипФ", "УплПов", "Ряд", "Исполн", "ГрК", "Группа", "Сталь", "Сталь2", "ТипО", "Высота", "КлючБазы", "КлючПозиции", "Площадь", "Объём", "Длина", "ПарамАрм", "DNсорт", "ПорядокГруппы", "Статус", "Подк") | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modEngineBosses

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| BossName | 8 · 11 | Set bossTokens = CreateObject("Scripting.Dictionary") | Лексика обозначения, подстановка или условие разбора |
| BossName | 9 · 12 | bossTokens("EXEC") = bossExec | Лексика обозначения, подстановка или условие разбора |
| BossName | 10 · 13 | bossTokens("THREAD") = bossThread | Лексика обозначения, подстановка или условие разбора |
| BossName | 11 · 14 | bossTokens("L") = bossLength | Лексика обозначения, подстановка или условие разбора |
| BossName | 12 · 15 | bossTokens("ST") = bossSteel | Лексика обозначения, подстановка или условие разбора |
| BossName | 13 · 16 | BossName = BuildFromDict("BOSS", bossTokens) | Лексика обозначения, подстановка или условие разбора |
| WriteBoss | 36 · 39 | bossThread = CStr(BVal(bossRow, 3)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteBoss | 37 · 40 | bossBaseKey = CStr(BVal(bossRow, 6)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteBoss | 38 · 41 | bossMass = CDbl(BVal(bossRow, 5)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteBoss | 40 · 43 | bossUnit = CStr(TypeField("BOSS", 6)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteBoss | 41 · 44 | bossGroup = CStr(TypeField("BOSS", 11)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteBoss | 42 · 45 | bossPriority = CDbl(TypeField("BOSS", 10)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |

### modEngineFittings

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ElbowDesEx | 8 · 11 | Set tk = CreateObject("Scripting.Dictionary") | Лексика обозначения, подстановка или условие разбора |
| ElbowDesEx | 9 · 12 | tk("D") = NumTxt(d): tk("S") = NumTxt(s): tk("ANG") = NumTxt(ang) | Лексика обозначения, подстановка или условие разбора |
| ElbowDesEx | 10 · 13 | tk("P") = TokPodk(podk) | Лексика обозначения, подстановка или условие разбора |
| ElbowDesEx | 11 · 14 | tk("STSEG") = TokSteelSeg(st) | Лексика обозначения, подстановка или условие разбора |
| ElbowDes | 19 · 22 | ElbowDes = ElbowDesEx("ELBOW", d, s, ang, st, podk) | Лексика обозначения, подстановка или условие разбора |
| WriteElbowEx | 39 · 42 | ws.Cells(r, col("Ед.изм.")).value = TypeField(code, 6) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteElbowEx | 48 · 51 | ws.Cells(r, col("ПорядокГруппы")).value = TypeField(code, 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteElbowEx | 51 · 54 | ws.Cells(r, col("Масса 1 ед")).value = Application.WorksheetFunction.Round(CDbl(BVal(k, 6)) * ang / 90#, 2) | Чтение каталога для поля позиции «Масса 1 ед» |
| WriteElbowEx | 53 · 56 | ws.Cells(r, col("DNсорт")).value = BVal(k, 5) | Чтение каталога для поля позиции «DNсорт» |
| TeeDes | 111 · 114 | Set tk = CreateObject("Scripting.Dictionary") | Лексика обозначения, подстановка или условие разбора |
| TeeDes | 112 · 115 | tk("P") = TokPodk(podk) | Лексика обозначения, подстановка или условие разбора |
| TeeDes | 113 · 116 | tk("D") = NumTxt(d) | Лексика обозначения, подстановка или условие разбора |
| TeeDes | 114 · 117 | tk("T") = NumTxt(t) | Лексика обозначения, подстановка или условие разбора |
| TeeDes | 116 · 119 | tk("BR") = "" | Лексика обозначения, подстановка или условие разбора |
| TeeDes | 118 · 121 | tk("BR") = "-" & NumTxt(d1) & "х" & NumTxt(T1) | Лексика обозначения, подстановка или условие разбора |
| TeeDes | 120 · 123 | tk("STSEG") = TokSteelSeg(st) | Лексика обозначения, подстановка или условие разбора |
| TeeDes | 121 · 124 | TeeDes = BuildFromDict("TEE", tk) | Лексика обозначения, подстановка или условие разбора |
| WriteTee | 140 · 143 | ws.Cells(r, col("Ед.изм.")).value = TypeField("TEE", 6) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteTee | 150 · 153 | ws.Cells(r, col("ПорядокГруппы")).value = TypeField("TEE", 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteTee | 151 · 154 | ws.Cells(r, col("Масса 1 ед")).value = BVal(k, 9) | Чтение каталога для поля позиции «Масса 1 ед» |
| WriteTee | 153 · 156 | ws.Cells(r, col("DNсорт")).value = BVal(k, 5) | Чтение каталога для поля позиции «DNсорт» |
| FittingValues | 167–169 · 170 | Public Function FittingValues(ByVal fittingCode As String, ByVal field As Long, ByVal d As Variant, ByVal t As Variant, ByVal d1 As Variant, ByVal T1 As Variant, Optional ByVal teeMode As Long = 0) As Collection | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| FittingValues | 178 · 181 | If Abs(CDbl(BVal(r, i + 1)) - CDbl(filters(i))) &gt;= 0.001 Then | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FittingValues | 186 · 189 | matching = (BVal(r, 1) = BVal(r, 3) And BVal(r, 2) = BVal(r, 4)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FittingValues | 188 · 191 | matching = (BVal(r, 1) &lt;&gt; BVal(r, 3)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| TransValues | 203 · 206 | Set TransValues = FittingValues("TRANS", field, d, t, d1, T1) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| TransDes | 222 · 225 | Set tk = CreateObject("Scripting.Dictionary") | Лексика обозначения, подстановка или условие разбора |
| TransDes | 223 · 226 | tk("P") = TokPodk(podk) | Лексика обозначения, подстановка или условие разбора |
| TransDes | 224 · 227 | tk("D") = NumTxt(d) | Лексика обозначения, подстановка или условие разбора |
| TransDes | 225 · 228 | tk("T") = NumTxt(t) | Лексика обозначения, подстановка или условие разбора |
| TransDes | 226 · 229 | tk("D1") = NumTxt(d1) | Лексика обозначения, подстановка или условие разбора |
| TransDes | 227 · 230 | tk("T1") = NumTxt(T1) | Лексика обозначения, подстановка или условие разбора |
| TransDes | 228 · 231 | tk("STSEG") = TokSteelSeg(st) | Лексика обозначения, подстановка или условие разбора |
| TransDes | 229 · 232 | s = BuildFromDict("TRANS", tk) | Лексика обозначения, подстановка или условие разбора |
| TransDes | 230 · 233 | If lMulti And Not IsEmpty(L) Then s = s & ", L=" & NumTxt(L) & "мм" | Лексика обозначения, подстановка или условие разбора |
| WriteTrans | 249 · 252 | lMulti = (TransValues(6, d, t, d1, T1).count &gt; 1) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| WriteTrans | 254 · 257 | ws.Cells(r, col("Ед.изм.")).value = TypeField("TRANS", 6) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteTrans | 267 · 270 | ws.Cells(r, col("ПорядокГруппы")).value = TypeField("TRANS", 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteTrans | 268 · 271 | ws.Cells(r, col("Масса 1 ед")).value = BVal(k, 7) | Чтение каталога для поля позиции «Масса 1 ед» |
| WriteTrans | 270 · 273 | ws.Cells(r, col("DNсорт")).value = BVal(k, 5) | Чтение каталога для поля позиции «DNсорт» |
| ДиагностикаПереходов | 287–288 · 290 | msg = msg & r & ": D=" & BVal(r, 1) & " T=" & BVal(r, 2) & " D1=" & BVal(r, 3) & " T1=" & BVal(r, 4) & vbCrLf | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ДиагностикаПереходов | 290 · 293 | Set c = TransValues(2, 426, Empty, Empty, Empty) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| CapRow | 305 · 308 | If CStr(BVal(r, 6)) = key Then CapRow = r: Exit Function | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| CapDes | 313 · 316 | Set tk = CreateObject("Scripting.Dictionary") | Лексика обозначения, подстановка или условие разбора |
| CapDes | 314 · 317 | tk("P") = TokPodk(podk) | Лексика обозначения, подстановка или условие разбора |
| CapDes | 315 · 318 | tk("D") = NumTxt(d) | Лексика обозначения, подстановка или условие разбора |
| CapDes | 316 · 319 | tk("T") = NumTxt(t) | Лексика обозначения, подстановка или условие разбора |
| CapDes | 317 · 320 | tk("STSEG") = TokSteelSeg(st) | Лексика обозначения, подстановка или условие разбора |
| CapDes | 318 · 321 | CapDes = BuildFromDict("CAP", tk) | Лексика обозначения, подстановка или условие разбора |
| WriteCap | 337 · 340 | ws.Cells(r, col("Ед.изм.")).value = TypeField("CAP", 6) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteCap | 341 · 344 | ws.Cells(r, col("DN")).value = BVal(k, 1) | Чтение каталога для поля позиции «DN» |
| WriteCap | 344 · 347 | ws.Cells(r, col("Длина")).value = BVal(k, 5) | Чтение каталога для поля позиции «Длина» |
| WriteCap | 347 · 350 | ws.Cells(r, col("ПорядокГруппы")).value = TypeField("CAP", 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteCap | 348 · 351 | ws.Cells(r, col("Масса 1 ед")).value = BVal(k, 4) | Чтение каталога для поля позиции «Масса 1 ед» |
| WriteCap | 350 · 353 | ws.Cells(r, col("DNсорт")).value = BVal(k, 1) | Чтение каталога для поля позиции «DNсорт» |
| TransNameWithExec | 365 · 368 | letter = IIf(UCase$(Trim$(exec)) = "Э", "Э", "К") | Лексика обозначения, подстановка или условие разбора |
| TransNameWithExec | 366 · 369 | If Left$(nm, 10) = "Переход П " Then | Лексика обозначения, подстановка или условие разбора |
| TransNameWithExec | 367 · 370 | TransNameWithExec = "Переход П " & letter & "-" & Mid$(nm, 11) | Лексика обозначения, подстановка или условие разбора |
| TransNameWithExec | 368 · 371 | ElseIf Left$(nm, 8) = "Переход " Then | Лексика обозначения, подстановка или условие разбора |
| TransNameWithExec | 369 · 372 | TransNameWithExec = "Переход " & letter & "-" & Mid$(nm, 9) | Лексика обозначения, подстановка или условие разбора |

### modEngineFlanges

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| FlangeValues | 13 · 16 | If Not IsEmpty(dn) Then ok = (Abs(BNum(r, 1, "tFlanges") - CDbl(dn)) &lt; 0.001) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FlangeValues | 14 · 17 | If ok And Not IsEmpty(pn) Then ok = (Abs(BNum(r, 2, "tFlanges") - CDbl(pn)) &lt; 0.001) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FlangeValues | 15 · 18 | If ok And Not IsEmpty(typ) Then ok = (Abs(BNum(r, 3, "tFlanges") - CDbl(typ)) &lt; 0.001) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FlangeDes | 38 · 41 | Set tk = CreateObject("Scripting.Dictionary") | Лексика обозначения, подстановка или условие разбора |
| FlangeDes | 39 · 42 | tk("DN") = NumTxt(dn) | Лексика обозначения, подстановка или условие разбора |
| FlangeDes | 40 · 43 | tk("PN") = NumTxt(pn) | Лексика обозначения, подстановка или условие разбора |
| FlangeDes | 41 · 44 | tk("Тип") = CStr(typ) | Лексика обозначения, подстановка или условие разбора |
| FlangeDes | 42 · 45 | tk("Ряд") = "1" | Лексика обозначения, подстановка или условие разбора |
| FlangeDes | 43 · 46 | tk("Упл") = CStr(upl) | Лексика обозначения, подстановка или условие разбора |
| FlangeDes | 44 · 47 | tk("ST") = st | Лексика обозначения, подстановка или условие разбора |
| FlangeDes | 45 · 48 | tk("ГрК") = grk | Лексика обозначения, подстановка или условие разбора |
| FlangeDes | 46 · 49 | FlangeDes = BuildFromDict("FLANGE", tk) | Лексика обозначения, подстановка или условие разбора |
| WriteFlange | 66 · 69 | ws.Cells(r, col("Ед.изм.")).value = TypeField("FLANGE", 6) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteFlange | 77 · 80 | ws.Cells(r, col("ПорядокГруппы")).value = TypeField("FLANGE", 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteFlange | 78 · 81 | ws.Cells(r, col("Масса 1 ед")).value = BVal(k, 6) | Чтение каталога для поля позиции «Масса 1 ед» |
| BlindFlDes | 95 · 98 | Set tk = CreateObject("Scripting.Dictionary") | Лексика обозначения, подстановка или условие разбора |
| BlindFlDes | 96 · 99 | tk("DN") = NumTxt(dn) | Лексика обозначения, подстановка или условие разбора |
| BlindFlDes | 97 · 100 | tk("PN") = NumTxt(pn) | Лексика обозначения, подстановка или условие разбора |
| BlindFlDes | 98 · 101 | tk("Упл") = CStr(upl) | Лексика обозначения, подстановка или условие разбора |
| BlindFlDes | 99 · 102 | tk("Ряд") = CStr(ryad) | Лексика обозначения, подстановка или условие разбора |
| BlindFlDes | 100 · 103 | tk("ST") = st | Лексика обозначения, подстановка или условие разбора |
| BlindFlDes | 101 · 104 | tk("ГрК") = grk | Лексика обозначения, подстановка или условие разбора |
| BlindFlDes | 102 · 105 | BlindFlDes = BuildFromDict("BLIND_FL", tk) | Лексика обозначения, подстановка или условие разбора |
| WriteBlindFl | 121 · 124 | ws.Cells(r, col("Ед.изм.")).value = TypeField("BLIND_FL", 6) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteBlindFl | 131 · 134 | ws.Cells(r, col("ПорядокГруппы")).value = TypeField("BLIND_FL", 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteBlindFl | 132 · 135 | ws.Cells(r, col("Масса 1 ед")).value = BVal(k, 5) | Чтение каталога для поля позиции «Масса 1 ед» |
| BlindIntRow | 156 · 159 | If CStr(BVal(r, 6)) = key Then BlindIntRow = r: Exit Function | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| BlindIntDes | 164 · 167 | Set tk = CreateObject("Scripting.Dictionary") | Лексика обозначения, подстановка или условие разбора |
| BlindIntDes | 165 · 168 | tk("EXEC") = IIf(isTurn, "поворотная", "с хвостовиком") | Лексика обозначения, подстановка или условие разбора |
| BlindIntDes | 166 · 169 | tk("TYP") = CStr(typ) | Лексика обозначения, подстановка или условие разбора |
| BlindIntDes | 167 · 170 | tk("DN") = NumTxt(dn) | Лексика обозначения, подстановка или условие разбора |
| BlindIntDes | 168 · 171 | tk("PN") = NumTxt(pn) | Лексика обозначения, подстановка или условие разбора |
| BlindIntDes | 169 · 172 | tk("ST") = st | Лексика обозначения, подстановка или условие разбора |
| BlindIntDes | 170 · 173 | BlindIntDes = BuildFromDict("BLIND_INT", tk) | Лексика обозначения, подстановка или условие разбора |
| WriteBlindInt | 189 · 192 | ws.Cells(r, col("Ед.изм.")).value = TypeField("BLIND_INT", 6) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteBlindInt | 198 · 201 | ws.Cells(r, col("ПорядокГруппы")).value = TypeField("BLIND_INT", 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteBlindInt | 199 · 202 | ws.Cells(r, col("Масса 1 ед")).value = BVal(k, 5) | Чтение каталога для поля позиции «Масса 1 ед» |

### modEngineLists

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| FillList | 85 · 88 | cbo.AddItem Replace(Format$(arr(i) / 10#, "0.0"), ".", ",") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillTypes | 115 · 118 | c = Trim$(CStr(SprVal("tTypes", r, 1))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FillTypes | 116 · 119 | If Len(c) &gt; 0 And Left$(c, 4) &lt;&gt; "SUP_" And Left$(c, 5) &lt;&gt; "PIPE_" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillTypes | 119 · 122 | names(n) = CStr(SprVal("tTypes", r, 2)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FillTypes | 120 · 123 | If IsNumeric(SprVal("tTypes", r, 10)) Then ords(n) = CDbl(SprVal("tTypes", r, 10)) Else ords(n) = 9999 | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FillTypes | 121 · 124 | g = Trim$(CStr(SprVal("tTypes", r, 11))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FillTypes | 140 · 143 | cbo.AddItem "" | Допустимый вариант выбора в cbo |

### modEnginePipes

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| PipeDes | 21 · 24 | Set tk = CreateObject("Scripting.Dictionary") | Лексика обозначения, подстановка или условие разбора |
| PipeDes | 22 · 25 | tk("D") = NumTxt(d) | Лексика обозначения, подстановка или условие разбора |
| PipeDes | 23 · 26 | tk("S") = NumTxt(s) | Лексика обозначения, подстановка или условие разбора |
| PipeDes | 24 · 27 | tk("s") = NumTxt(s) | Лексика обозначения, подстановка или условие разбора |
| PipeDes | 25 · 28 | tk("GRP") = grp | Лексика обозначения, подстановка или условие разбора |
| PipeDes | 26 · 29 | tk("ST") = st | Лексика обозначения, подстановка или условие разбора |
| PipeDes | 27 · 30 | If code = "PIPE_WELD" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| PipeDes | 29 · 32 | If k &gt; 0 Then tk("TTG") = CStr(BVal(k, 7)) Else tk("TTG") = "" | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WritePipeEx | 48 · 51 | ws.Cells(r, col("Ед.изм.")).value = TypeField(code, 6) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WritePipeEx | 56 · 59 | ws.Cells(r, col("ПорядокГруппы")).value = TypeField(code, 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WritePipeEx | 59 · 62 | ws.Cells(r, col("Масса 1 ед")).value = BVal(k, 4) | Чтение каталога для поля позиции «Масса 1 ед» |
| WritePipeEx | 61 · 64 | ws.Cells(r, col("Площадь")).value = BVal(k, 5) | Чтение каталога для поля позиции «Площадь» |
| WritePipeEx | 62 · 65 | ws.Cells(r, col("Объём")).value = BVal(k, 6) | Чтение каталога для поля позиции «Объём» |
| WritePipeEx | 63 · 66 | ws.Cells(r, col("DNсорт")).value = BVal(k, 3) | Чтение каталога для поля позиции «DNсорт» |

### modEngineSupports

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SupportKey | 30 · 33 | If Right$(s, 1) = "в" Then s = Left$(s, Len(s) - 1) | Лексика обозначения, подстановка или условие разбора |
| SupportKey | 31 · 34 | If Right$(s, 1) = "О" Then s = Left$(s, Len(s) - 1) | Лексика обозначения, подстановка или условие разбора |
| SupportDes | 38 · 41 | Set tk = CreateObject("Scripting.Dictionary") | Лексика обозначения, подстановка или условие разбора |
| SupportDes | 39 · 42 | tk("D") = NumTxt(d) | Лексика обозначения, подстановка или условие разбора |
| SupportDes | 40 · 43 | tk("EXEC") = exec | Лексика обозначения, подстановка или условие разбора |
| SupportDes | 41 · 44 | tk("ST") = steel | Лексика обозначения, подстановка или условие разбора |
| SupportDes | 42 · 45 | tk("FIX") = IIf(fixed, " (в комплекте с упором)", "") | Лексика обозначения, подстановка или условие разбора |
| WriteSupport | 65 · 68 | If CStr(BVal(k, 5)) = dbKey Then | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteSupport | 66 · 69 | mass = BNum(k, 4, sCode) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteSupport | 77 · 80 | ws.Cells(r, col("Ед.изм.")).value = TypeField(sCode, 6) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteSupport | 84 · 87 | ws.Cells(r, col("ПорядокГруппы")).value = TypeField(sCode, 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |

### modEngineValves

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ValveDes | 34 · 37 | lines(n) = TypeField(code, 2) & " DN " & NumTxt(dn) & " PN " & PnMpa(CDbl(pn)) & " МПа.": n = n + 1 | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveDes | 37 · 40 | If code &lt;&gt; "CHECK_VALVE_F" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ValveDes | 38 · 41 | lines(n) = "Тип управления – " & ValveDriveCaption(driveMode) & ".": n = n + 1 | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 44 · 47 | lines(n) = "Класс герметичности " & kl & " по ГОСТ 9544-2015.": n = n + 1 | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| ValveDes | 46 · 49 | lines(n) = "Температура рабочей среды – до " & ValveTemperature(tTo) & " °С." | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 48 · 51 | lines(n) = "Температура рабочей среды – от " & ValveTemperature(tFrom) & " до " & ValveTemperature(tTo) & " °С." | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 51 · 54 | lines(n) = "Материал корпуса – " & korp & ".": n = n + 1 | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 52 · 55 | lines(n) = "Климатическое исполнение " & klim & " по ГОСТ 15150-69.": n = n + 1 | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| ValveDes | 53 · 56 | lines(n) = "Рабочая среда – " & LCase$(sred) & ".": n = n + 1 | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 54 · 57 | lines(n) = "Уплотнительные поверхности фланцев – " & Replace(upl, "-", " и ") & ".": n = n + 1 | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 57 · 60 | p = Split(params, "&#124;") | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 60 · 63 | hasKompl = (p(7) = "1") Or (p(10) = "1") Or (p(12) = "1") Or (p(14) = "1") Or (p(16) = "1") Or (p(17) = "1") | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 62 · 65 | lines(n) = "В комплекте с:": n = n + 1 | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 63 · 66 | If p(7) = "1" Then | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 65 · 68 | zpType = IIf(InStr(p(8), "хвостовик") &gt; 0, "с хвостовиком", "поворотной") | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 66 · 69 | lines(n) = "заглушкой " & zpType & " по ГОСТ Р 71797-2024 из стали " & p(9) & ";" | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| ValveDes | 69 · 72 | If p(10) = "1" Then | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 73 · 76 | Case "E", "F": blindType = " типа " & p(19) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ValveDes | 76 · 79 | lines(n) = "заглушкой" & blindType & " по ГОСТ 34785-2021 из стали " & p(11) & ";" | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| ValveDes | 79 · 82 | If p(12) = "1" Then | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 81 · 84 | If p(10) = "1" Then flWord = "ответным фланцем" Else flWord = "ответными фланцами" | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 82 · 85 | lines(n) = flWord & " типа " & p(13) & " по ГОСТ 33259-2015" & ";" | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| ValveDes | 85 · 88 | If p(14) = "1" Then | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 87 · 90 | If p(15) = "ПОН" Then prGost = "ГОСТ 15180-86" Else prGost = "ГОСТ Р 52376-2005" | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| ValveDes | 88 · 91 | lines(n) = "прокладками " & p(15) & " по " & prGost & ";" | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 91 · 94 | If p(16) = "1" Then | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 92 · 95 | lines(n) = "шпильками по ГОСТ 9066-75 из стали 35" & ";" | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| ValveDes | 95 · 98 | If p(17) = "1" Then | Лексика обозначения, подстановка или условие разбора |
| ValveDes | 96 · 99 | lines(n) = "гайками по ГОСТ 9064-75 из стали 35;" | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| ValveDes | 99 · 102 | lines(n - 1) = Left$(lines(n - 1), Len(lines(n - 1)) - 1) & "." | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 113 · 116 | j = "резьбовой": th = "": tD = "внутренняя" | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 115 · 118 | p = Split(params, "&#124;") | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 121 · 124 | lines(n) = "Кран шаровой муфтовый DN " & NumTxt(dn) & " PN " & PnMpa(CDbl(pn)) & " МПа.": n = n + 1 | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 123 · 126 | driveMode = ValveDriveFromParams("VALVE_M", params) | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 124 · 127 | lines(n) = "Тип управления – " & ValveDriveCaption(driveMode) & ".": n = n + 1 | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 129 · 132 | If j = "под приварку" Then | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 130 · 133 | lines(n) = "Тип присоединения – под приварку." | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 132 · 135 | lines(n) = "Тип присоединения – резьбовой " & th & " (" & tD & " резьба)." | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 135 · 138 | lines(n) = "Класс герметичности " & kl & " по ГОСТ 9544-2015.": n = n + 1 | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| ValveMDes | 137 · 140 | lines(n) = "Температура рабочей среды – до " & ValveTemperature(tTo) & " °С." | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 139 · 142 | lines(n) = "Температура рабочей среды – от " & ValveTemperature(tFrom) & " до " & ValveTemperature(tTo) & " °С." | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 142 · 145 | lines(n) = "Материал корпуса – " & korp & ".": n = n + 1 | Лексика обозначения, подстановка или условие разбора |
| ValveMDes | 143 · 146 | lines(n) = "Климатическое исполнение " & klim & " по ГОСТ 15150-69.": n = n + 1 | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| ValveMDes | 144 · 147 | lines(n) = "Рабочая среда – " & LCase$(sred) & ".": n = n + 1 | Лексика обозначения, подстановка или условие разбора |
| WriteValveEx | 180 · 183 | If code = "CHECK_VALVE_F" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| WriteValveEx | 217 · 220 | ws.Cells(r, col("Ед.изм.")).value = TypeField(code, 6) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteValveEx | 222 · 225 | If k &gt; 0 Then ws.Cells(r, col("Длина")).value = BVal(k, 5) | Чтение каталога для поля позиции «Длина» |
| WriteValveEx | 231 · 234 | ws.Cells(r, col("ПорядокГруппы")).value = TypeField(code, 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteValveM | 304 · 307 | ws.Cells(r, col("Ед.изм.")).value = TypeField("VALVE_M", 6) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| WriteValveM | 309 · 312 | If k &gt; 0 Then ws.Cells(r, col("Длина")).value = BVal(k, 5) | Чтение каталога для поля позиции «Длина» |
| WriteValveM | 318 · 321 | ws.Cells(r, col("ПорядокГруппы")).value = TypeField("VALVE_M", 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveBaseMass | 343 · 346 | If IsNumeric(BVal(k, 4)) Then ValveBaseMass = CDbl(BVal(k, 4)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveKomplMass | 356–358 · 359 | If CStr(BVal(r, 1)) = "1" And CStr(BVal(r, 2)) = p(8) And Abs(BNum(r, 3, "tBlinds_Int") - dn) &lt; 0.001 And Abs(BNum(r, 4, "tBlinds_Int") - pn) &lt; 0.001 Then | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveKomplMass | 359 · 362 | t = t + BNum(r, 5, "tBlinds_Int") | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveKomplMass | 367–369 · 370 | If Abs(BNum(r, 1, "tBlindsFl") - dn) &lt; 0.001 And Abs(BNum(r, 2, "tBlindsFl") - pn) &lt; 0.001 And CStr(BVal(r, 3)) = "1" Then | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveKomplMass | 370 · 373 | t = t + BNum(r, 5, "tBlindsFl") | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveKomplMass | 380–383 · 383 | If Abs(BNum(r, 1, "tFlanges") - dn) &lt; 0.001 And Abs(BNum(r, 2, "tFlanges") - pn) &lt; 0.001 And CStr(BVal(r, 3)) = p(13) And CStr(BVal(r, 4)) = flUpl Then | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveKomplMass | 384 · 387 | t = t + nFl * BNum(r, 6, "tFlanges") | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveKomplMissing | 411–413 · 414 | If CStr(BVal(r, 1)) = "1" And CStr(BVal(r, 2)) = p(8) And Abs(BNum(r, 3, "tBlinds_Int") - dn) &lt; 0.001 And Abs(BNum(r, 4, "tBlinds_Int") - pn) &lt; 0.001 Then found = True: Exit For | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveKomplMissing | 422–424 · 425 | If Abs(BNum(r, 1, "tBlindsFl") - dn) &lt; 0.001 And Abs(BNum(r, 2, "tBlindsFl") - pn) &lt; 0.001 And CStr(BVal(r, 3)) = "1" Then found = True: Exit For | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveKomplMissing | 435–438 · 438 | If Abs(BNum(r, 1, "tFlanges") - dn) &lt; 0.001 And Abs(BNum(r, 2, "tFlanges") - pn) &lt; 0.001 And CStr(BVal(r, 3)) = p(13) And CStr(BVal(r, 4)) = flUpl Then found = True: Exit For | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| IsValveType | 449 · 452 | Case "VALVE", "VALVE_M", "GATE_VALVE_FL", "CHECK_VALVE_F": IsValveType = True | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modExporter

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SortKey | 83 | Case "Module": o = 1 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| SortKey | 84 | Case "Form": o = 2 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| SortKey | 85 | Case "Document": o = 3 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ExportProjectCodeCombined | 107 | Case 1 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ExportProjectCodeCombined | 109 | Case 3 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ExportProjectCodeCombined | 111 | Case 100 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| KindName | 129 | Case 1: KindName = "Module" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| KindName | 130 | Case 3: KindName = "Form" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| KindName | 131 | Case 100: KindName = "Document" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| SubFolder | 138 | Case "Module": SubFolder = "Modules" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| SubFolder | 139 | Case "Form": SubFolder = "Forms" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| SubFolder | 140 | Case "Document": SubFolder = "Sheets" | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modExportResult

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ReviewStampRows | 83 · 86 | For Each stampColumn In Array(1, 3, 6) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ReviewStampRows | 86 · 89 | missed = missed & Choose((stampColumn + 1) \ 2, "должность", "фамилия", "дата") | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modExportText

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| PrepareExportText | 13 · 16 | prefixText = Trim$(CStr(SprVal("tNormDocs", i, 1))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |

### modLayout

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SvcNames | 38–41 · 41 | SvcNames = Array("Тип", "D", "S", "Угол", "D2", "S2", "DN", "PN", "ТипФ", "УплПов", "Ряд", "Исполн", "ГрК", "Группа", "Сталь", "Сталь2", "ТипО", "Высота", "КлючБазы", "КлючПозиции", "Площадь", "Объём", "Длина", "ПарамАрм", "№ввода", "Статус", "DNсорт", "ПорядокГруппы", "Подк") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ДиагностикаКолонок | 166–167 · 169 | nm = Array("Наименование", "Ед.изм.", "Кол-во", "Масса 1 ед", "Масса всего", "Тип", "УплПов", "№ввода", "Подк") | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modLayoutFormat

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SetBlockBorders | 93 · 96 | For Each v In Array(2, 4, 7, 9) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ApplyBlockFormat | 164 · 167 | SetListDV ws.Cells(s, 9), STATE_LIST | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ApplyBlockFormat | 165 · 168 | SetListDV ws.Cells(s + 1, 9), GOST_CLASS_LIST, False | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ApplyBlockFormat | 166 · 169 | SetListDV ws.Cells(s + 2, 9), TRTS_CLASS_LIST, False | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ApplyBlockFormat | 167 · 170 | SetListDV ws.Cells(s + 2, 5), TEST_MED_LIST | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ApplyBlockFormat | 168 · 171 | SetListDV ws.Cells(s + 2, 7), TIGHT_MED_LIST | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ApplyBlockFormat | 169 · 172 | SetListDV ws.Cells(s + 3, 2), INS_LIST | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ApplyBlockFormat | 170 · 173 | SetListDV ws.Cells(s + 3, 8), HEIGHT_LIST | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FitPositionText | 233 · 236 | sourceColumns = Array(1, 2, 3, 4, 5, 6, 7, 9, 10, WORK_COMMENT_COL) | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modLayoutHighlight

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ПодсветитьДублиУчастка | 117 · 120 | aName = ColArray(ws, cB, h + 1, e) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ПодсветитьДублиУчастка | 118 · 121 | aUnit = ColArray(ws, cU, h + 1, e) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ПодсветитьДублиУчастка | 119 · 122 | aMass = ColArray(ws, cm, h + 1, e) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ПодсветитьДублиУчастка | 120 · 123 | aNote = ColArray(ws, cN, h + 1, e) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ПодсветитьДублиУчастка | 121 · 124 | aType = ColArray(ws, cT, h + 1, e) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ПодсветитьДублиУчастка | 122 · 125 | aStat = ColArray(ws, cS, h + 1, e) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ПодсветитьДублиУчастка | 123 · 126 | If cQ &gt; 0 Then aQuiz = ColArray(ws, cQ, h + 1, e) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ПодсветитьДублиУчастка | 124 · 127 | If cH &gt; 0 Then aHeight = ColArray(ws, cH, h + 1, e) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| PaintDataMissing | 278 · 281 | If t = "ELBOW" Or t = "ELBOW_1DN" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| PaintDataMissing | 284 · 287 | If t = "TRANS" Or t = "CAP" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modLayoutSections

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ВставитьБлок | 197 · 200 | ShSv().Cells(s + 1, 8).value = "Категория по ГОСТ:" | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| ОбновитьСпискиУчастков | 348 · 351 | SetListDV ShSv().Cells(r + 2, 7), "пневм.,(не проводить)" | Разрешённые значения выпадающего списка рабочего листа |

### modLayoutValveDisplay

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| CanonicalPositionCaption | 8 · 11 | If Not IsValveType(CStr(ws.Cells(r, col("Тип")).Value2)) Then Exit Function | Лексика обозначения, подстановка или условие разбора |

### modLayoutWelds

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ОбновитьСтыкиУчастка | 119–121 · 122 | old(CStr(CDbl(v))) = Array( ws.Cells(s + 1, c).value, ws.Cells(s + 1, c + 1).value, ws.Cells(s + 2, c).value, ws.Cells(s + 2, c + 1).value) | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modMenu

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| МенюПрименитьЗону | 95 · 98 | Case "SEC": tags = "tSecEdit,tSecAbove,tSecBelow,tSecDel,tSort,tSortAll,tCalc,tBorders" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| МенюПрименитьЗону | 96 · 99 | Case "HDR": tags = "tSecEdit,tPosEdit,tPosAddAbove,tPosAdd,tRowInsAbove,tRowIns,tPosClear,tRowDel,tSort,tSortAll,tCalc,tBorders" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| МенюПрименитьЗону | 97 · 100 | Case "POS": tags = "tPosEdit,tPosAddAbove,tPosAdd,tRowInsAbove,tRowIns,tPosClear,tRowDel,tSort,tSortAll,tCalc,tBorders" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| МенюПрименитьЗону | 98 · 101 | Case "GAP": tags = "tGapAdd,tSortAll,tCalc,tBorders" | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modPaint

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| TeeMainLenM | 79 · 82 | If IsNumeric(BVal(rr, 6)) Then | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| TeeMainLenM | 80 · 83 | f = CDbl(BVal(rr, 6)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |

### modRecognize

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| RecognizeAndWrite | 27 · 30 | If StrComp(Left$(sFull, 10), "Бобышка 1-", vbTextCompare) = 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 32 · 35 | If Left$(sFull, 6) = "Труба " Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 33 · 36 | If InStr(sFull, "ГОСТ 8734") &gt; 0 Then | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 34 · 37 | pipeCode = "PIPE_SMLS_CD" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 35 · 38 | ElseIf InStr(sFull, "ГОСТ 10704") &gt; 0 Then | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 36 · 39 | pipeCode = "PIPE_WELD" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 38 · 41 | pipeCode = "PIPE_SMLS" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 40 · 43 | posA = InStr(sFull, " / ") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 44 · 47 | posB = InStr(core, " ГОСТ"): If posB = 0 Then Exit Function | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 46 · 49 | parts = Split(core, "х"): If UBound(parts) &lt;&gt; 1 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 48 · 51 | parts = Split(segB, " "): If UBound(parts) &lt; 1 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 54 · 57 | ElseIf Left$(sFull, 6) = "Отвод " Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 56 · 59 | podk = (Left$(core, 2) = "П ") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 58 · 61 | posB = InStr(core, " ГОСТ"): If posB = 0 Then Exit Function | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 61 · 64 | parts = Split(core, "-"): If UBound(parts) &lt;&gt; 1 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 64 · 67 | Case 30, 45, 60, 90 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RecognizeAndWrite | 67 · 70 | parts = Split(parts(1), "х"): If UBound(parts) &lt;&gt; 1 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 70 · 73 | If InStr(Replace(sFull, " ", ""), "30753") &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 71 · 74 | WriteElbowEx tgt, "ELBOW_1DN", dMain, thk, ang, stl, podk | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 73 · 76 | WriteElbowEx tgt, "ELBOW", dMain, thk, ang, stl, podk | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 77 · 80 | ElseIf Left$(sFull, 8) = "Тройник " Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 79 · 82 | podk = (Left$(core, 2) = "П ") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 81 · 84 | posB = InStr(core, " ГОСТ"): If posB = 0 Then Exit Function | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 84 · 87 | If InStr(core, "-") &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 85 · 88 | parts = Split(core, "-"): If UBound(parts) &lt;&gt; 1 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 87 · 90 | parts = Split(segBr, "х"): If UBound(parts) &lt;&gt; 1 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 93 · 96 | parts = Split(segA, "х"): If UBound(parts) &lt;&gt; 1 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 103 · 106 | ElseIf Left$(sFull, 8) = "Переход " Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 105 · 108 | podk = (Left$(core, 2) = "П ") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 107 · 110 | exec = "К" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 108 · 111 | If Left$(core, 2) = "К-" Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 109 · 112 | exec = "К": core = Mid$(core, 3) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 110 · 113 | ElseIf Left$(core, 2) = "Э-" Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 111 · 114 | exec = "Э": core = Mid$(core, 3) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 114 · 117 | posA = InStr(core, ", L=") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 116 · 119 | lenMm = ToNum(Replace(Mid$(core, posA + 4), "мм", "")) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 119 · 122 | posB = InStr(core, " ГОСТ"): If posB = 0 Then Exit Function | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 122 · 125 | parts = Split(core, "-"): If UBound(parts) &lt;&gt; 1 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 124 · 127 | parts = Split(segA, "х"): If UBound(parts) &lt;&gt; 1 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 126 · 129 | parts = Split(segBr, "х"): If UBound(parts) &lt;&gt; 1 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 130 · 133 | Set vals = TransValues(6, dMain, thk, dBr, branchWall) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RecognizeAndWrite | 146 · 149 | ElseIf Left$(sFull, 7) = "Фланец " Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 148 · 151 | posB = InStr(core, " ГОСТ"): If posB = 0 Then Exit Function | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 150 · 153 | parts = Split(core, "-"): If UBound(parts) &lt;&gt; 6 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 157 · 160 | ElseIf Left$(sFull, 8) = "Заглушка" Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 158 · 161 | If InStr(sFull, "ГОСТ Р 71797") &gt; 0 Then | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 159 · 162 | isTurn = (InStr(sFull, "поворотная") &gt; 0) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 161 · 164 | core = Mid$(sFull, InStr(sFull, "поворотная") + 11) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 163 · 166 | core = Mid$(sFull, InStr(sFull, "хвостовиком") + 12) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 165 · 168 | posB = InStr(core, " ГОСТ"): If posB = 0 Then Exit Function | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 167 · 170 | parts = Split(core, "-"): If UBound(parts) &lt;&gt; 3 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 170 · 173 | ElseIf InStr(sFull, "ГОСТ 34785") &gt; 0 Then | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 172 · 175 | posB = InStr(core, " ГОСТ"): If posB = 0 Then Exit Function | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 174 · 177 | parts = Split(core, "-"): If UBound(parts) &lt;&gt; 5 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 180 · 183 | podk = (Left$(core, 2) = "П ") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 182 · 185 | posB = InStr(core, " ГОСТ"): If posB = 0 Then Exit Function | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeAndWrite | 185 · 188 | parts = Split(core, "х"): If UBound(parts) &lt;&gt; 1 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 191 · 194 | ElseIf InStr(1, sFull, "Кран шаровой муфтовый", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 193 · 196 | line1 = Replace(Replace(vLines(0), "DN ", "DN"), "PN ", "PN") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 194 · 197 | PosDN = InStr(line1, "DN") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 196 · 199 | dnStr = "" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 198 · 201 | If Mid$(line1, i, 1) &gt;= "0" And Mid$(line1, i, 1) &lt;= "9" Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 206 · 209 | posPN = InStr(line1, "PN") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 208 · 211 | pnStr = "" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 211 · 214 | If (cH &gt;= "0" And cH &lt;= "9") Or cH = "," Or cH = "." Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 220 · 223 | vKl = "A": vTFrom = "": vTTo = "": vKorp = "сталь 20": vKlim = "У1": vSred = "" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 221 · 224 | vJoin = "резьбовой": vThread = "": vDir = "внутренняя" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 223 · 226 | If InStr(1, vLines(li), "Тип присоединения", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 224 · 227 | If InStr(1, vLines(li), "под приварку", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 225 · 228 | vJoin = "под приварку": vThread = "": vDir = "" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 227 · 230 | vJoin = "резьбовой" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 228 · 231 | posA = InStr(1, vLines(li), "резьбовой ", vbTextCompare) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 230 · 233 | posB = InStr(sTmp, " (") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 232 · 235 | If Right$(vThread, 1) = "." Then vThread = Left$(vThread, Len(vThread) - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 233 · 236 | If InStr(1, vLines(li), "наружная", vbTextCompare) &gt; 0 Then vDir = "наружная" Else vDir = "внутренняя" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 236 · 239 | If InStr(1, vLines(li), "Класс герметичности", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 237 · 240 | posA = InStr(vLines(li), "Класс герметичности") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 239 · 242 | If InStr(vKl, " по") &gt; 0 Then vKl = Left$(vKl, InStr(vKl, " по") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 241 · 244 | If InStr(1, vLines(li), "Температура рабочей среды", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 242 · 245 | posA = InStr(1, vLines(li), " от ") + 1 | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 243 · 246 | posB = InStr(1, vLines(li), " до ") + 1 | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 247 · 250 | If InStr(vTTo, "°") &gt; 0 Then vTTo = Trim$(Left$(vTTo, InStr(vTTo, "°") - 1)) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 250 · 253 | If InStr(vTTo, "°") &gt; 0 Then vTTo = Trim$(Left$(vTTo, InStr(vTTo, "°") - 1)) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 253 · 256 | If InStr(1, vLines(li), "Материал корпуса", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 254 · 257 | posA = InStr(vLines(li), "Материал корпуса") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 256 · 259 | If InStr(vKorp, ".") &gt; 0 Then vKorp = Left$(vKorp, InStr(vKorp, ".") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 258 · 261 | If InStr(1, vLines(li), "Климатическое исполнение", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 259 · 262 | posA = InStr(vLines(li), "Климатическое исполнение") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 261 · 264 | If InStr(vKlim, " по") &gt; 0 Then vKlim = Left$(vKlim, InStr(vKlim, " по") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 263 · 266 | If InStr(1, vLines(li), "Рабочая среда", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 264 · 267 | posA = InStr(vLines(li), "Рабочая среда") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 266 · 269 | If InStr(vSred, ".") &gt; 0 Then vSred = Left$(vSred, InStr(vSred, ".") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 269 · 272 | params = vKl & "&#124;" & vTFrom & "&#124;" & vTTo & "&#124;" & vKorp & "&#124;" & vKlim & "&#124;" & vSred & "&#124;" & vJoin & "&#124;" & vThread & "&#124;" & vDir | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 271 · 274 | If ValveDriveMass("VALVE_M", dMain, thk, driveMode) &lt;= 0 Then Exit Function | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RecognizeAndWrite | 273 · 276 | savedParams = ExistingPoweredParams(tgt, "VALVE_M", dMain, thk, driveMode) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 275 · 278 | massEdits = StoredMassEdits("VALVE_M", savedParams) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 276 · 279 | parts = Split(savedParams, "&#124;") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 277 · 280 | savedMass = val(Replace(parts(9), ",", ".")) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 279 · 282 | params = Join(parts, "&#124;") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 284–286 · 287 | ElseIf InStr(1, sFull, "Кран шаровой фланцевый", vbTextCompare) &gt; 0 Or InStr(1, sFull, "Задвижка клиновая фланцевая", vbTextCompare) &gt; 0 Or InStr(1, sFull, "Клапан обратный фланцевый", vbTextCompare) = 1 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 287 · 290 | If InStr(1, sFull, "Клапан обратный фланцевый", vbTextCompare) = 1 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 288 · 291 | armCode = "CHECK_VALVE_F" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 289 · 292 | ElseIf InStr(1, sFull, "Задвижка", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 290 · 293 | armCode = "GATE_VALVE_FL" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 292 · 295 | armCode = "VALVE" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 295 · 298 | line1 = Replace(Replace(vLines(0), "DN ", "DN"), "PN ", "PN") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 296 · 299 | PosDN = InStr(line1, "DN") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 298 · 301 | dnStr = "" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 300 · 303 | If Mid$(line1, i, 1) &gt;= "0" And Mid$(line1, i, 1) &lt;= "9" Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 308 · 311 | posPN = InStr(line1, "PN") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 310 · 313 | pnStr = "" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 313 · 316 | If (cH &gt;= "0" And cH &lt;= "9") Or cH = "," Or cH = "." Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 320 · 323 | If armCode = "CHECK_VALVE_F" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RecognizeAndWrite | 325 · 328 | If armCode &lt;&gt; "CHECK_VALVE_F" Then driveMode = DriveInDescription(vLines) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RecognizeAndWrite | 326 · 329 | vKl = "A": vTFrom = "": vTTo = "": vKorp = "сталь 20": vKlim = "У1": vSred = "": vUpl = "B-B" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 328 · 331 | If InStr(1, vLines(li), "Класс герметичности", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 329 · 332 | posA = InStr(vLines(li), "Класс герметичности") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 331 · 334 | If InStr(vKl, " по") &gt; 0 Then vKl = Left$(vKl, InStr(vKl, " по") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 333 · 336 | If InStr(1, vLines(li), "Температура рабочей среды", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 334 · 337 | posA = InStr(1, vLines(li), " от ") + 1 | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 335 · 338 | posB = InStr(1, vLines(li), " до ") + 1 | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 339 · 342 | If InStr(vTTo, "°") &gt; 0 Then vTTo = Trim$(Left$(vTTo, InStr(vTTo, "°") - 1)) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 342 · 345 | If InStr(vTTo, "°") &gt; 0 Then vTTo = Trim$(Left$(vTTo, InStr(vTTo, "°") - 1)) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 345 · 348 | If InStr(1, vLines(li), "Материал корпуса", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 346 · 349 | posA = InStr(vLines(li), "Материал корпуса") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 348 · 351 | If InStr(vKorp, ".") &gt; 0 Then vKorp = Left$(vKorp, InStr(vKorp, ".") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 350 · 353 | If InStr(1, vLines(li), "Климатическое исполнение", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 351 · 354 | posA = InStr(vLines(li), "Климатическое исполнение") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 353 · 356 | If InStr(vKlim, " по") &gt; 0 Then vKlim = Left$(vKlim, InStr(vKlim, " по") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 355 · 358 | If InStr(1, vLines(li), "Рабочая среда", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 356 · 359 | posA = InStr(vLines(li), "Рабочая среда") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 358 · 361 | If InStr(vSred, ".") &gt; 0 Then vSred = Left$(vSred, InStr(vSred, ".") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 360–361 · 363 | If InStr(1, vLines(li), "Уплотнительная поверхност", vbTextCompare) &gt; 0 Or InStr(1, vLines(li), "Уплотнительные поверхност", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 362 · 365 | posA = InStr(vLines(li), " – ") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 363 · 366 | If posA = 0 Then posA = InStr(vLines(li), " — ") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 364 · 367 | If posA = 0 Then posA = InStr(vLines(li), " - ") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 366 · 369 | vUpl = Replace(Trim$(Mid$(vLines(li), posA + 3)), " и ", "-") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 367 · 370 | If InStr(vUpl, ".") &gt; 0 Then vUpl = Left$(vUpl, InStr(vUpl, ".") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 371 · 374 | zpFlag = "0": zpExec = "Поворотная заглушка": zpSt = "20" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 372 · 375 | zfFlag = "0": zfSt = "20" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 373 · 376 | ofFlag = "0": ofTyp = "11" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 374 · 377 | prFlag = "0": prTyp = "СНП" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 375 · 378 | shFlag = "0": gFlag = "0" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 379 · 382 | If InStr(1, s, "Заглушкой", vbTextCompare) &gt; 0 And InStr(s, "71797") &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 380 · 383 | zpFlag = "1" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 381 · 384 | If InStr(1, s, "хвостовиком", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 382 · 385 | zpExec = "Заглушка с хвостовиком" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 384 · 387 | zpExec = "Поворотная заглушка" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 386 · 389 | posA = InStr(1, s, "из стали", vbTextCompare) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 389 · 392 | If InStr(zpSt, ".") &gt; 0 Then zpSt = Left$(zpSt, InStr(zpSt, ".") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 390 · 393 | If InStr(zpSt, ";") &gt; 0 Then zpSt = Left$(zpSt, InStr(zpSt, ";") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 393 · 396 | If InStr(1, s, "Заглушкой", vbTextCompare) &gt; 0 And InStr(s, "34785") &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 394 · 397 | zfFlag = "1" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 395 · 398 | If InStr(1, s, "Заглушкой типа E ", vbTextCompare) = 1 Then face = "E" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 396 · 399 | If InStr(1, s, "Заглушкой типа F ", vbTextCompare) = 1 Then face = "F" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 397 · 400 | posA = InStr(1, s, "из стали", vbTextCompare) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 400 · 403 | If InStr(zfSt, ".") &gt; 0 Then zfSt = Left$(zfSt, InStr(zfSt, ".") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 401 · 404 | If InStr(zfSt, ";") &gt; 0 Then zfSt = Left$(zfSt, InStr(zfSt, ";") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 404 · 407 | If InStr(1, s, "фланц", vbTextCompare) &gt; 0 And InStr(s, "33259") &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 405 · 408 | ofFlag = "1" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 406 · 409 | posA = InStr(1, s, "типа", vbTextCompare) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 409 · 412 | If InStr(ofTyp, " ") &gt; 0 Then ofTyp = Left$(ofTyp, InStr(ofTyp, " ") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 412 · 415 | If InStr(1, s, "Прокладками", vbTextCompare) &gt; 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 413 · 416 | prFlag = "1" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 414 · 417 | posA = InStr(1, s, "Прокладками", vbTextCompare) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 416 · 419 | If InStr(prTyp, " ") &gt; 0 Then prTyp = Left$(prTyp, InStr(prTyp, " ") - 1) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 418 · 421 | If InStr(1, s, "Шпильками", vbTextCompare) &gt; 0 Then shFlag = "1" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 419 · 422 | If InStr(1, s, "Гайками", vbTextCompare) &gt; 0 Then gFlag = "1" | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 422–427 · 425 | params = vKl & "&#124;" & vTFrom & "&#124;" & vTTo & "&#124;" & vKorp & "&#124;" & vKlim & "&#124;" & vSred & "&#124;" & vUpl & "&#124;" & zpFlag & "&#124;" & zpExec & "&#124;" & zpSt & "&#124;" & zfFlag & "&#124;" & zfSt & "&#124;" & ofFlag & "&#124;" & ofTyp & "&#124;" & prFlag & "&#124;" & prTyp & "&#124;" & shFlag & "&#124;" & gFlag | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 431 · 434 | If armCode &lt;&gt; "CHECK_VALVE_F" Then savedParams = ExistingPoweredParams(tgt, armCode, dMain, thk, driveMode) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RecognizeAndWrite | 434 · 437 | parts = Split(savedParams, "&#124;") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 435 · 438 | savedMass = val(Replace(parts(18), ",", ".")) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 439 · 442 | params = Join(parts, "&#124;") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 444 · 447 | ElseIf Left$(sFull, 6) = "Опора " Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 445 · 448 | isFixed = (InStr(sFull, "(в комплекте с упором)") &gt; 0) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 446 · 449 | posB = InStr(sFull, "-ОСТ"): If posB = 0 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 448 · 451 | parts = Split(core, "-"): If UBound(parts) &lt;&gt; 3 Then Exit Function | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 451 · 454 | Case "ВП": supCode = "SUP_VP" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RecognizeAndWrite | 452 · 455 | Case "ТО": supCode = "SUP_TO" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RecognizeAndWrite | 453 · 456 | Case "ХБ": supCode = "SUP_HB" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RecognizeAndWrite | 454 · 457 | Case "КП": supCode = "SUP_KP" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RecognizeAndWrite | 455 · 458 | Case "КХ": supCode = "SUP_KH" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RecognizeAndWrite | 458 · 461 | isWaste = (Right$(exec, 1) = "в") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 460 · 463 | isHole = (Right$(exec, 1) = "О") | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 462 · 465 | isWelded = (InStr(exec, "С") &gt; 0) | Лексика обозначения, подстановка или условие разбора |
| RecognizeAndWrite | 463 · 466 | baseExec = Replace(exec, "С", "") | Лексика обозначения, подстановка или условие разбора |
| SteelFromCore | 477 · 480 | If Right$(coreTxt, 6) = "-09Г2С" Then SteelFromCore = "09Г2С" Else SteelFromCore = "20" | Лексика обозначения, подстановка или условие разбора |
| StripSteel | 481 · 484 | If stl &lt;&gt; "20" Then StripSteel = Left$(coreTxt, Len(coreTxt) - 6) Else StripSteel = coreTxt | Лексика обозначения, подстановка или условие разбора |
| DriveInDescription | 490 · 493 | If StrComp(Replace(Trim$(lines(1)), " — ", " – "), "Тип управления – " & ValveDriveCaption(i) & ".", vbTextCompare) = 0 Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeBoss | 512 · 515 | Const bossSuffix As String = " ОСТ 26.260.460-99" | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| RecognizeBoss | 515 · 518 | bossParts = Split(Mid$(bossText, 11, Len(bossText) - 10 - Len(bossSuffix)), "-", 4) | Лексика обозначения, подстановка или условие разбора |
| RecognizeBoss | 517 · 520 | For i = 1 To SprRows("tSteels") | Лексика обозначения, подстановка или условие разбора |
| RecognizeBoss | 518 · 521 | bossSteel = CStr(SprVal("tSteels", i, 1)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| SavedTransitionLength | 532 · 535 | If CStr(ws.Cells(r, col("Тип")).Value2) &lt;&gt; "TRANS" Then Exit Function | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modReportData

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| CollectAndAggregateSpec | 78 · 81 | If hasQ And Left$(typ, 4) = "PIPE" And pipeCoeff &lt;&gt; 1# Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FindSpecColumns | 128 · 131 | Case "Наименование": If cName = 0 Then cName = c | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FindSpecColumns | 129 · 132 | Case "Опросной лист", "Опросный лист": If cQuiz = 0 Then cQuiz = c | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FindSpecColumns | 130 · 133 | Case "Ед. изм.", "Ед.изм.": If cUnit = 0 Then cUnit = c | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FindSpecColumns | 131 · 134 | Case "Кол-во": If cQty = 0 Then cQty = c | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FindSpecColumns | 132 · 135 | Case "Масса 1 ед": If cMass1 = 0 Then cMass1 = c | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FindSpecColumns | 133 · 136 | Case "Примечание": If cNote = 0 Then cNote = c | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FindSpecColumns | 134 · 137 | Case "Тип": If cType = 0 Then cType = c | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ReportFittingVariant | 361 · 364 | Case "ELBOW", "ELBOW_1DN": sizeField = "Угол" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ReportFittingVariant | 362 · 365 | Case "TEE": sizeField = "S2" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ReportFittingVariant | 363 · 366 | Case "TRANS": sizeField = "Длина" | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modSort

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| PrepareElementSort | 26 · 29 | code = UCase$(Trim$(CStr(SprVal("tTypes", i, 1)))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| PrepareElementSort | 28 · 31 | priority = SprVal("tTypes", i, 10) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| PrepareNonstandardAnchors | 47 · 50 | nsCandidate.ValvePriority = 12 | Соответствие категории, подпись группы или приоритет варианта |
| PrepareNonstandardAnchors | 49 · 52 | nsCandidate.ValvePriority = 0 | Соответствие категории, подпись группы или приоритет варианта |
| PrepareNonstandardAnchors | 50 · 53 | For nsMode = 0 To 3 | Соответствие категории, подпись группы или приоритет варианта |
| PrepareNonstandardAnchors | 63 · 66 | If nsGroup = 3 Then nsFirstGroup = 1 | Соответствие категории, подпись группы или приоритет варианта |
| PrepareNonstandardAnchors | 64 · 67 | If nsGroup = 14 Then nsFirstGroup = 13 | Соответствие категории, подпись группы или приоритет варианта |
| PrepareNonstandardAnchors | 65 · 68 | If nsGroup = 15 Then nsFirstGroup = 1 | Соответствие категории, подпись группы или приоритет варианта |
| PrepareNonstandardAnchors | 66 · 69 | If mNonstandardAnchor(nsGroup).TypeSequence = 0 Then nsFirstGroup = 1 | Соответствие категории, подпись группы или приоритет варианта |
| PrepareNonstandardAnchors | 69 · 72 | nsCandidate.NonstandardLast = 0 | Соответствие категории, подпись группы или приоритет варианта |
| CatalogOrder | 81 · 84 | labelText = UCase$(Trim$(CStr(SprVal(tableName, i, 1)))) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FillElementSortKey | 128 · 131 | Case "VALVE", "VALVE_M", "GATE_VALVE_FL", "CHECK_VALVE_F" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 133 · 136 | Case "PIPE_SMLS", "PIPE_SMLS_CD", "PIPE_WELD" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 138 · 141 | Case "ELBOW", "ELBOW_1DN" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 144 · 147 | Case "TEE" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 153 · 156 | Case "TRANS" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 155 · 158 | .NumberKey(2) = FixedOrder(UCase$(execCode), Array("К", "Э")) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 162 · 165 | Case "CAP" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 167 · 170 | Case "SUP_KH", "SUP_KP", "SUP_HB", "SUP_VP", "SUP_TO" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 170 · 173 | Case "FLANGE", "BLIND_FL" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 171 · 174 | If code = "FLANGE" Then .NumberKey(1) = FixedOrder(CStr(SortFieldNumber(data, "ТипФ")), Array("11", "1")) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 174 · 177 | .NumberKey(4) = FixedOrder(SortFieldText(data, "Ряд"), Array("1", "2")) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 175 · 178 | .NumberKey(5) = FixedOrder(UCase$(SortFieldText(data, "УплПов")), Array("F", "E", "B")) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 177 · 180 | .NumberKey(7) = FixedOrder(UCase$(SortFieldText(data, "ГрК")), Array("I", "II", "III", "IV", "V")) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 178 · 181 | Case "BOSS" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 183 · 186 | Case "BLIND_INT" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 184 · 187 | .NumberKey(1) = FixedOrder(SortFieldText(data, "ТипФ"), Array("2", "1")) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillElementSortKey | 187 · 190 | .NumberKey(4) = FixedOrder(execCode, Array(BlindIntExecBase(True), BlindIntExecBase(False))) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| FillSupportOrder | 205 · 208 | Case "SUP_KH", "SUP_KP" | Соответствие категории, подпись группы или приоритет варианта |
| FillSupportOrder | 212 · 215 | Case "SUP_HB" | Соответствие категории, подпись группы или приоритет варианта |
| FillSupportOrder | 213 · 216 | .NumberKey(2) = FixedOrder(plainExec, Array("А", "Б", "В", "Г")) | Соответствие категории, подпись группы или приоритет варианта |
| FillSupportOrder | 214 · 217 | Case "SUP_VP" | Соответствие категории, подпись группы или приоритет варианта |
| FillSupportOrder | 216 · 219 | .NumberKey(3) = FixedOrder(plainExec, Array("А1", "А2", "Б1", "Б2")) | Соответствие категории, подпись группы или приоритет варианта |
| FillSupportOrder | 217 · 220 | Case "SUP_TO" | Соответствие категории, подпись группы или приоритет варианта |
| FillSupportOrder | 218 · 221 | .NumberKey(2) = FixedOrder(plainExec, Array("А1", "А2")) | Соответствие категории, подпись группы или приоритет варианта |
| FillSupportOrder | 221 · 224 | .NumberKey(6) = FixedOrder(steelCode, Array("20", "09Г2С", "ВСТ3ПС")) | Соответствие категории, подпись группы или приоритет варианта |
| ValveSortPriority | 261 · 264 | Case "VALVE": ValveSortPriority = Choose(driveMode + 1, 9, 7, 1, 2) | Код и режим управления → ранг сортировки |
| ValveSortPriority | 262 · 265 | Case "VALVE_M": ValveSortPriority = Choose(driveMode + 1, 10, 10, 3, 4) | Код и режим управления → ранг сортировки |
| ValveSortPriority | 263 · 266 | Case "GATE_VALVE_FL": ValveSortPriority = Choose(driveMode + 1, 11, 8, 5, 6) | Код и режим управления → ранг сортировки |
| ValveSortPriority | 264 · 267 | Case "CHECK_VALVE_F": ValveSortPriority = 12 | Код и режим управления → ранг сортировки |

### modStampSync

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SyncStampEdit | 22 · 25 | For Each fieldRef In Array("G3", "G6", "H7", "H9") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| СкопироватьДанныеШтампов | 64 · 67 | For Each columnNo In Array(1, 3, 5, 6) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| CacheStampCodes | 98 · 101 | SplitStampCode CStr(Лист6.Range("G1").Value2), mSpecBase, ending | Лексика обозначения, подстановка или условие разбора |
| CacheStampCodes | 99 · 102 | SplitStampCode CStr(Лист7.Range("G1").Value2), mPipeBase, ending | Лексика обозначения, подстановка или условие разбора |

### modTemp

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| TempAuthor | 12 · 15 | Case "", "пользователь", "user", "admin", "administrator", "пользователь windows" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ДобавитьВоВременнуюБазу | 161–162 · 164 | ws.Range("A1:I1").value = Array("Наименование", "Масса 1 ед", "Ед.изм.", "Дата", "Автор", "Участок", "Статус", "Комментарий админа", "Книга") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| NonstandardCatalog | 268–270 · 271 | NonstandardCatalog = Array("Кран шаровой", "Задвижка", "Прочая арматура", "Труба", "Отвод", "Тройник", "Переход", "Заглушка эллиптическая", "Опора", "Фланец", "Заглушка фланцевая", "Заглушка межфланцевая", "Бобышка", "Прочие закладные детали", "Прочее") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| NonstandardGroup | 277 · 280 | If StrComp(Trim$(nsCode), nsLabels(nsIndex), vbTextCompare) = 0 Then | Соответствие категории, подпись группы или приоритет варианта |
| NonstandardGroup | 284 · 287 | Case "VALVE", "VALVE_M": NonstandardGroup = 1 | Тип изделия → группа для классификации |
| NonstandardGroup | 285 · 288 | Case "GATE_VALVE_FL": NonstandardGroup = 2 | Тип изделия → группа для классификации |
| NonstandardGroup | 286 · 289 | Case "PIPE_SMLS", "PIPE_SMLS_CD", "PIPE_WELD": NonstandardGroup = 4 | Тип изделия → группа для классификации |
| NonstandardGroup | 287 · 290 | Case "ELBOW", "ELBOW_1DN": NonstandardGroup = 5 | Тип изделия → группа для классификации |
| NonstandardGroup | 288 · 291 | Case "TEE": NonstandardGroup = 6 | Тип изделия → группа для классификации |
| NonstandardGroup | 289 · 292 | Case "TRANS": NonstandardGroup = 7 | Тип изделия → группа для классификации |
| NonstandardGroup | 290 · 293 | Case "CAP": NonstandardGroup = 8 | Тип изделия → группа для классификации |
| NonstandardGroup | 291 · 294 | Case "FLANGE": NonstandardGroup = 10 | Тип изделия → группа для классификации |
| NonstandardGroup | 292 · 295 | Case "BLIND_FL": NonstandardGroup = 11 | Тип изделия → группа для классификации |
| NonstandardGroup | 293 · 296 | Case "BLIND_INT": NonstandardGroup = 12 | Тип изделия → группа для классификации |
| NonstandardGroup | 294 · 297 | Case "BOSS", "EMB_BOSS": NonstandardGroup = 13 | Тип изделия → группа для классификации |
| NonstandardGroup | 297 · 300 | Case IsValveType(nsCode): NonstandardGroup = 3 | Тип изделия → группа для классификации |
| NonstandardGroup | 298 · 301 | Case Left$(nsCode, 4) = "SUP_": NonstandardGroup = 9 | Тип изделия → группа для классификации |
| NonstandardGroup | 299 · 302 | Case Left$(nsCode, 4) = "EMB_": NonstandardGroup = 14 | Тип изделия → группа для классификации |
| NonstandardGroup | 300 · 303 | Case Else: NonstandardGroup = 15 | Тип изделия → группа для классификации |
| NonstandardReportSection | 306 · 309 | NonstandardReportSection = Choose(nsGroup, 1, 1, 1, 2, 2, 2, 2, 2, 3, 4, 4, 4, 5, 5, 6) | Группа позиции → раздел отчёта |
| RecognizeLocalNonstandard | 340 · 343 | If Len(CStr(ws.Cells(r, col("Тип")).Value2)) &gt; 0 Then Exit Sub | Лексика обозначения, подстановка или условие разбора |
| RecognizeLocalNonstandard | 345 · 348 | If CStr(ws.Cells(r, col("Статус")).Value2) = "НЕСТАНДАРТ ОТПРАВЛЕН" Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeLocalNonstandard | 346 · 349 | If CStr(ws.Cells(r, col("КлючПозиции")).Value2) = tempIdentity Then Exit Sub | Лексика обозначения, подстановка или условие разбора |
| RecognizeLocalNonstandard | 354 · 357 | If CStr(ws.Cells(sourceRow, col("Статус")).Value2) = "НЕСТАНДАРТ ОТПРАВЛЕН" Then | Лексика обозначения, подстановка или условие разбора |
| RecognizeLocalNonstandard | 367 · 370 | ws.Cells(r, col("КлючПозиции")).ClearContents | Лексика обозначения, подстановка или условие разбора |
| RecognizeLocalNonstandard | 368 · 371 | ws.Cells(r, col("Статус")).Value2 = "НЕСТАНДАРТ" | Лексика обозначения, подстановка или условие разбора |

### modTestPressure

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| CurveAt | 116 · 119 | If TextKey(mValues(i, 1)) = curve And TextKey(mValues(i, 3)) = kind Then | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| CurveAt | 117 · 120 | If Not NumberOK(mValues(i, 2)) Or Not NumberOK(mValues(i, 4)) Then Exit Function | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| CurveAt | 118 · 121 | If Len(TextKey(mValues(i, 5))) = 0 Then Exit Function | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| CurveAt | 119 · 122 | x = CDbl(mValues(i, 2)): y = CDbl(mValues(i, 4)) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileStress | 146 · 149 | curve = TextKey(mProfiles(i, 9)): kind = TextKey(mProfiles(i, 13)) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileStress | 147 · 150 | If Len(curve) = 0 Or Len(TextKey(mProfiles(i, 15))) = 0 Then Exit Function | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileStress | 148 · 151 | If Not NumberOK(mProfiles(i, 11)) Or Not NumberOK(mProfiles(i, 12)) Then Exit Function | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileStress | 149 · 152 | If Not NumberOK(mProfiles(i, 14)) Then Exit Function | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileStress | 150 · 153 | nt = CDbl(mProfiles(i, 11)): nv = CDbl(mProfiles(i, 12)) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileStress | 163 · 166 | If t &lt; 20# Or t &gt; CDbl(mProfiles(i, 14)) Then Exit Function | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileRatio | 179–180 · 182 | If TextKey(mProfiles(i, 2)) = code And SteelKey(mProfiles(i, 3)) = steel And TextKey(mProfiles(i, 4)) = nd Then | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileRatio | 181 · 184 | pGroup = TextKey(mProfiles(i, 5)) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileRatio | 183 · 186 | If Not NumberOK(mProfiles(i, 17)) Or Not NumberOK(mProfiles(i, 18)) Then GoTo nextProfile | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileRatio | 184 · 187 | dMin = CDbl(mProfiles(i, 17)): dMax = CDbl(mProfiles(i, 18)) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileRatio | 186 · 189 | mode = TextKey(mProfiles(i, 6)) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileRatio | 190 · 193 | If Not NumberOK(mProfiles(i, 7)) Or Not NumberOK(mProfiles(i, 8)) Then GoTo nextProfile | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileRatio | 191 · 194 | w = CDbl(wall): a = CDbl(mProfiles(i, 7)): b = CDbl(mProfiles(i, 8)) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileRatio | 198 · 201 | If TextKey(mProfiles(i, 10)) = "ПРЕДВАРИТЕЛЬНЫЙ" Then | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileRatio | 202 · 205 | If Len(note) = 0 Then note = CStr(mProfiles(i, 16)) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| ProfileRatio | 218 · 221 | why = "неполные/некорректные данные или температура вне диапазона: " & CStr(mProfiles(match, 1)) | Позиционное чтение или фильтр каталога — связать поле с именованным заголовком |
| RowRatio | 254 · 257 | nd = TextKey(BVal(k, 7)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| RowRatio | 256 · 259 | nd = TextKey(TypeField(code, 5)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |

### modValveMass

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| MassFromParams | 54 · 57 | If code = "VALVE_M" Then idx = 9 Else idx = 18 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ParamsFromForm | 62 · 65 | If code = "VALVE_M" Then Exit Function | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| UplFromForm | 79 · 82 | If code = "VALVE_M" Then Exit Function | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| MassDefaults | 88 · 91 | If code &lt;&gt; "VALVE_M" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| MassEditStart | 114 · 117 | If code = "VALVE_M" Then MassEditStart = 11 Else MassEditStart = 21 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| MassInit | 147 · 150 | If Not IsArray(edits) And code &lt;&gt; "CHECK_VALVE_F" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| MassResetField | 177 · 180 | If code = "CHECK_VALVE_F" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| MassRefresh | 220 · 223 | If code = "CHECK_VALVE_F" Then | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| MassRefresh | 229 · 232 | If driveMode &gt; 0 Then .Caption = Choose(driveMode, "Масса редуктора, кг", "Масса электропривода, кг", "Масса пневмопривода, кг") | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| MassAsk | 248 · 251 | If code = "CHECK_VALVE_F" Then firstMassField = 2 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ValveDriveCaption | 278 · 281 | Case 1: ValveDriveCaption = "ручное через редуктор" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ValveDriveCaption | 279 · 282 | Case 2: ValveDriveCaption = "через электропривод" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ValveDriveCaption | 280 · 283 | Case 3: ValveDriveCaption = "через пневмопривод" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ValveDriveCaption | 281 · 284 | Case Else: ValveDriveCaption = "ручное" | Лексика обозначения, подстановка или условие разбора |
| ValveDriveMass | 292 · 295 | If code = "CHECK_VALVE_F" Or driveMode &lt; 1 Or driveMode &gt; 3 Then Exit Function | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ValveDriveMass | 296 · 299 | driveWeightCell = BVal(catalogRow, 6 + driveMode) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveDriveFromParams | 305 · 308 | Case "VALVE_M": field = 10 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ValveDriveFromParams | 306 · 309 | Case "VALVE", "GATE_VALVE_FL": field = 20 | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ValveDriveFromParams | 313 · 316 | Case "1", "2", "3": ValveDriveFromParams = CLng(parts(field)) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ValvePositionDrive | 329 · 332 | Case "VALVE", "VALVE_M", "GATE_VALVE_FL" | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| RefreshValvePositionKey | 338 · 341 | Case "VALVE", "VALVE_M", "GATE_VALVE_FL", "CHECK_VALVE_F" | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modWordCore

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SafeFileName | 222 · 225 | bad = Array("/", "\", ":", "*", "?", """", "&lt;", "&gt;", "&#124;") | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modWordSignatures

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| PrepareStampSignatures | 20 · 23 | names = Array("разраб", "пров", "глав_спец", "нач_отд", "н_контр", "гип") | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modWordSpec

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SpecSectionLabel | 239–240 · 242 | SpecSectionLabel = Choose(sectionIndex, "Трубопроводная арматура", "Трубы и детали трубопроводов", "Опоры трубопроводов", "Фланцы и фланцевые заглушки", "Закладные детали", "Прочее", "Антикоррозионное покрытие") | Соответствие категории, подпись группы или приоритет варианта |

### modWordStamp

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ВыбратьВыходнойДокумент | 183 · 186 | Case "1": ExportSpecToWord | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| ВыбратьВыходнойДокумент | 184 · 187 | Case "2": ExportVtToWord | Допустимый вариант, условие выбора, предустановка или соответствие типа |

### modWordVt

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| FillVtPassport | 240–241 · 243 | tags = Array("Продукт", "Участок", "Среда", "Начало", "Конец", "Изоляция", "ГГОСТ", "КГОСТ", "ГТРТС", "КТРТС", "РД", "РДР", "РТ", "РТР", "ИП", "ИГ", "ДПр", "ДПл", "ДГ") | Нормативная ссылка, распознаваемый фрагмент или текст обозначения |
| FillVtPassport | 242–250 · 245 | values = Array(ReadColStr(ws, s, 2), ReadColStr(ws, s, 1), ReadColStr(ws, s, 9), ReadColStr(ws, s + 1, 2), ReadColStr(ws, s + 2, 2), ReadColStr(ws, s + 3, 2), klass, VtCategory(ReadColStr(ws, s + 1, 9), klass, " "), groupCode, VtCategory(ReadColStr(ws, s + 2, 9), groupCode, "-"), VtNumber(ReadColStr(ws, s + 2, 4)), VtNumber(ReadColStr(ws, s + 3, 4)), VtNumber(ReadColStr(ws, s, 4)), VtNumber(ReadColStr(ws, s + 1, 4)), ReadColStr(ws, s + 2, 5), ReadColStr(ws, s + 2, 7), VtNumber(ReadColStr(ws, s + 3, 5)), VtNumber(ReadColStr(ws, s + 3, 6)), VtNumber(ReadColStr(ws, s + 3, 7))) | Допустимый вариант, условие выбора, предустановка или соответствие типа |
| VtCategory | 282 · 285 | If Len(prefix) = 0 Then | Соответствие категории, подпись группы или приоритет варианта |

### modWorkData

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| LengthsOfPosition | 39 · 42 | If dimRow &gt; 0 Then sizeMm = 2# * PositiveNumber(BVal(dimRow, 6)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| LengthsOfPosition | 46 · 49 | If dimRow &gt; 0 Then sizeMm = PositiveNumber(BVal(dimRow, 5)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| LengthsOfPosition | 57 · 60 | If dimRow &gt; 0 Then sizeMm = PositiveNumber(BVal(dimRow, 7)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| LengthsOfPosition | 63 · 66 | If dimRow &gt; 0 Then sizeMm = PositiveNumber(BVal(dimRow, 7)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| LengthsOfPosition | 72 · 75 | If dimRow &gt; 0 Then sizeMm = PositiveNumber(BVal(dimRow, 5)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FlangeLengthMm | 138–140 · 141 | If Abs(BNum(i, 1, "tFlanges") - dn) &lt; 0.001 And Abs(BNum(i, 2, "tFlanges") - pn) &lt; 0.001 And CStr(BVal(i, 3)) = flangeType And CStr(BVal(i, 4)) = surfaceCode And PositiveNumber(BVal(i, 5)) = flangeSeries Then | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| FlangeLengthMm | 141 · 144 | FlangeLengthMm = PositiveNumber(BVal(i, 8)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveAccessoriesMm | 173 · 176 | If dimRow &gt; 0 Then ownMm = PositiveNumber(BVal(dimRow, 7)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |
| ValveAccessoriesMm | 185 · 188 | If dimRow &gt; 0 Then ownMm = PositiveNumber(BVal(dimRow, 7)) | Обращение к полю через позицию во внутреннем массиве, загруженном по заголовкам |

### Лист1

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| IsCopiedCheckValve | 319 · 322 | If CStr(Me.Cells(r, col("Тип")).Value2) &lt;&gt; "CHECK_VALVE_F" Then Exit Function | Допустимый вариант, условие выбора, предустановка или соответствие типа |

## 2. Требуется дополнительное инженерное обсуждение

### modAKZ

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| CollectAKZAreas | 33 · 36 | If CStr(ws.Cells(s, MARKCOL).Value2) = "SEC" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| CollectAKZAreas | 35 · 38 | If Not IsDemolitionSection(s) And CStr(ws.Cells(h, MARKCOL).Value2) = "HDR" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| CollectAKZAreas | 40 · 43 | For r = h + 1 To e | Предел, коэффициент, условие применимости или вычислительное правило |
| CollectAKZAreas | 43 · 46 | If missing Then missingRows = missingRows + 1 | Предел, коэффициент, условие применимости или вычислительное правило |
| CollectAKZAreas | 44 · 47 | If area &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| CollectAKZAreas | 45 · 48 | underground = (StrComp(Trim$(CStr(ws.Cells(r, COL_HEIGHT).Value2)), "Подземная", vbTextCompare) = 0) | Предел, коэффициент, условие применимости или вычислительное правило |
| IsAKZCasing | 66 · 69 | If Left$(materialCode, 4) = "PIPE" Or materialCode = "ELBOW" Or materialCode = "ELBOW_1DN" Then | Применимость инженерной методики к типу |
| CalculateAKZ | 83 · 86 | If aboveBare &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| CalculateAKZ | 89 · 92 | If coatingAreas.AboveGrey &gt; 0 Then AddAKZLine lines, lineCount, 24, grey | Предел, коэффициент, условие применимости или вычислительное правило |
| CalculateAKZ | 90 · 93 | If coatingAreas.AboveYellow &gt; 0 Then AddAKZLine lines, lineCount, 124, yellow | Предел, коэффициент, условие применимости или вычислительное правило |
| CalculateAKZ | 96 · 99 | marking = Application.WorksheetFunction.RoundUp((aboveBare + insulatedAbove) * AKZ_IDENT_PERCENT / 100#, 2) | Предел, коэффициент, условие применимости или вычислительное правило |
| CalculateAKZ | 97 · 100 | If marking &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| CalculateAKZ | 103 · 106 | If casingArea &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| CalculateAKZ | 105 · 108 | AddAKZLine lines, lineCount, 44, RoundAKZ(casingArea * AKZ_BITUMEN_RATE) | Предел, коэффициент, условие применимости или вычислительное правило |
| CalculateAKZ | 106 · 109 | AddAKZLine lines, lineCount, 45, RoundAKZ(casingArea * AKZ_TAPE_LAYERS * AKZ_TAPE_RATE) | Предел, коэффициент, условие применимости или вычислительное правило |
| CalculateAKZ | 107 · 110 | AddAKZLine lines, lineCount, 46, RoundAKZ(casingArea * AKZ_WRAP_RATE) | Предел, коэффициент, условие применимости или вычислительное правило |
| CalculateAKZ | 110 · 113 | If totalArea &gt; 0 Then AddAKZLine lines, lineCount, 48, RoundAKZ(totalArea * AKZ_ABRASIVE_RATE) | Предел, коэффициент, условие применимости или вычислительное правило |
| NormalizeAKZArea | 114 · 117 | If actualArea &lt;= 0 Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| NormalizeAKZArea | 115 · 118 | NormalizeAKZArea = Application.WorksheetFunction.Round(actualArea, 2) | Предел, коэффициент, условие применимости или вычислительное правило |
| NormalizeAKZArea | 116 · 119 | If NormalizeAKZArea &lt; 0.01 Then NormalizeAKZArea = 0.01 | Предел, коэффициент, условие применимости или вычислительное правило |
| AddPrimedBlock | 121 · 124 | If area &lt;= 0 Then Exit Sub | Предел, коэффициент, условие применимости или вычислительное правило |
| SolventAKZ | 145 · 148 | SolventAKZ = RoundAKZ(coatings * AKZ_SOLVENT_PERCENT / 100#) | Предел, коэффициент, условие применимости или вычислительное правило |

### modAKZConfig

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 3 · 6 | Public Const AKZ_PRIMER_RATE As Double = 0.19 | Норма расхода, число слоёв, доля или точность расчёта |
| Объявления | 4 · 7 | Public Const AKZ_ENAMEL_RATE As Double = 0.15 | Норма расхода, число слоёв, доля или точность расчёта |
| Объявления | 5 · 8 | Public Const AKZ_BITUMEN_RATE As Double = 0.32 | Норма расхода, число слоёв, доля или точность расчёта |
| Объявления | 6 · 9 | Public Const AKZ_TAPE_RATE As Double = 1.1 | Норма расхода, число слоёв, доля или точность расчёта |
| Объявления | 7 · 10 | Public Const AKZ_WRAP_RATE As Double = 1.1 | Норма расхода, число слоёв, доля или точность расчёта |
| Объявления | 8 · 11 | Public Const AKZ_ABRASIVE_RATE As Double = 0.03 | Норма расхода, число слоёв, доля или точность расчёта |
| Объявления | 9 · 12 | Public Const AKZ_IDENT_PERCENT As Double = 5 | Норма расхода, число слоёв, доля или точность расчёта |
| Объявления | 10 · 13 | Public Const AKZ_SOLVENT_PERCENT As Double = 10 | Норма расхода, число слоёв, доля или точность расчёта |
| Объявления | 11 · 14 | Public Const AKZ_PRECISION As Long = 1 | Норма расхода, число слоёв, доля или точность расчёта |
| Объявления | 12 · 15 | Public Const AKZ_TAPE_LAYERS As Long = 2 | Норма расхода, число слоёв, доля или точность расчёта |
| AKZLineDefinition | 17 · 20 | Case 22: AKZLineDefinition = Array("Антикоррозионное покрытие наружной поверхности надземных трубопроводов без теплоизоляции с рабочей температурой до 100 °C общей толщиной сухой плёнки не менее 160 мкм для категории коррозионной активности C4 по ИСО 12944 со сроком службы не менее 10 лет:", "м2", "") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 18 · 21 | Case 23: AKZLineDefinition = Array("– грунтовочный слой: двухкомпонентное толстослойное эпоксидное покрытие ИЗОЛЭП-mastic в один слой с толщиной сухой плёнки 100 мкм;", "кг", "ТУ 20.30.12-065-12288779-2017") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 19 · 22 | Case 24: AKZLineDefinition = Array("– покрывной слой: ПОЛИТОН-УР (УФ) RAL 7035 (светло-серый) в один слой с толщиной сухой плёнки 60 мкм;", "кг", "ТУ 2312-029-12288779-2002") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 20 · 23 | Case 25: AKZLineDefinition = Array("– растворитель: СОЛЬВ-ЭП в объёме не менее 10 % от общего количества ЛКМ.", "кг", "ТУ 20.30.22-106-12288779-2018") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 21 · 24 | Case 27: AKZLineDefinition = Array("Антикоррозионное покрытие наружной поверхности надземных трубопроводов с теплоизоляцией с рабочей температурой до 100 °C общей толщиной сухой плёнки не менее 100 мкм для категории коррозионной активности C4 по ИСО 12944 со сроком службы не менее 10 лет:", "м2", "") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 22 · 25 | Case 28: AKZLineDefinition = Array("– грунтовочный слой: двухкомпонентное толстослойное эпоксидное покрытие ИЗОЛЭП-mastic в один слой с толщиной сухой плёнки 100 мкм;", "кг", "ТУ 20.30.12-065-12288779-2017") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 23 · 26 | Case 29: AKZLineDefinition = Array("– растворитель: СОЛЬВ-ЭП в объёме не менее 10 % от общего количества ЛКМ.", "кг", "ТУ 20.30.22-106-12288779-2018") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 24 · 27 | Case 31: AKZLineDefinition = Array("Антикоррозионное покрытие наружной поверхности подземных трубопроводов без теплоизоляции с рабочей температурой до 100 °C общей толщиной сухой плёнки не менее 100 мкм для категории коррозионной активности C4 по ИСО 12944 со сроком службы не менее 10 лет:", "м2", "") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 25 · 28 | Case 32: AKZLineDefinition = Array("– грунтовочный слой: двухкомпонентное толстослойное эпоксидное покрытие ИЗОЛЭП-mastic в один слой с толщиной сухой плёнки 100 мкм;", "кг", "ТУ 20.30.12-065-12288779-2017") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 26 · 29 | Case 33: AKZLineDefinition = Array("– растворитель: СОЛЬВ-ЭП в объёме не менее 10 % от общего количества ЛКМ.", "кг", "ТУ 20.30.22-106-12288779-2018") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 27 · 30 | Case 35: AKZLineDefinition = Array("Антикоррозионное покрытие наружной поверхности подземных трубопроводов с теплоизоляцией с рабочей температурой до 100 °C общей толщиной сухой плёнки не менее 100 мкм для категории коррозионной активности C4 по ИСО 12944 со сроком службы не менее 10 лет:", "м2", "") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 28 · 31 | Case 36: AKZLineDefinition = Array("– грунтовочный слой: двухкомпонентное толстослойное эпоксидное покрытие ИЗОЛЭП-mastic в один слой с толщиной сухой плёнки 100 мкм;", "кг", "ТУ 20.30.12-065-12288779-2017") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 29 · 32 | Case 37: AKZLineDefinition = Array("– растворитель: СОЛЬВ-ЭП в объёме не менее 10 % от общего количества ЛКМ.", "кг", "ТУ 20.30.22-106-12288779-2018") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 30 · 33 | Case 39: AKZLineDefinition = Array("Опознавательная окраска надземных трубопроводов общей толщиной сухой плёнки не менее 60 мкм для категории коррозионной активности C4 по ИСО 12944 со сроком службы не менее 10 лет в объёме не менее 5 % от общей площади поверхности:", "м2", "") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 31 · 34 | Case 40: AKZLineDefinition = Array("– покрывной слой: ПОЛИТОН-УР (УФ) в один слой с толщиной сухой плёнки 60 мкм;", "кг", "ТУ 2312-029-12288779-2002") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 32 · 35 | Case 41: AKZLineDefinition = Array("– растворитель: СОЛЬВ-ЭП в объёме не менее 10 % от общего количества ЛКМ.", "кг", "ТУ 20.30.22-106-12288779-2018") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 35 · 38 | Case 45: AKZLineDefinition = Array("– лента полимерно-битумная толщиной не менее 2,0 мм (в два слоя);", "м2", "ТУ 2245-019-05801545-2006") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 36 · 39 | Case 46: AKZLineDefinition = Array("– обёртка защитная полимерная с липким слоем, толщиной не менее 0,6 мм.", "м2", "ТУ 2245-004-01297858-99") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |
| AKZLineDefinition | 38 · 41 | Case 124: AKZLineDefinition = Array("– покрывной слой: ПОЛИТОН-УР (УФ) RAL 1023 (жёлтый) в один слой с толщиной сухой плёнки 60 мкм;", "кг", "ТУ 2312-029-12288779-2002") | Текст строки технологии и реквизиты материала; количественные требования согласует инженер |

### modCategory

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 4 · 7 | Private Const C_LABEL As Long = 3 | Предел, коэффициент, условие применимости или вычислительное правило |
| Объявления | 5 · 8 | Private Const C_D As Long = 4 | Предел, коэффициент, условие применимости или вычислительное правило |
| Объявления | 6 · 9 | Private Const C_STATE As Long = 9 | Предел, коэффициент, условие применимости или вычислительное правило |
| Объявления | 7 · 10 | Private Const C_CATG As Long = 9 | Предел, коэффициент, условие применимости или вычислительное правило |
| Объявления | 8 · 11 | Private Const C_CATT As Long = 9 | Предел, коэффициент, условие применимости или вычислительное правило |
| Объявления | 9 · 12 | Private Const C_CLASS As Long = 28 | Предел, коэффициент, условие применимости или вычислительное правило |
| Объявления | 12 · 15 | Private Const FLAG_NOT_CALC As Long = 13434879 | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalcCategories | 55 · 58 | If Len(klass) &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalcCategories | 56 · 59 | If HasNum(ws, s + 3, C_D) And HasNum(ws, s + 1, C_D) Then | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalcCategories | 65 · 68 | If Len(grp) &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalcCategories | 68 · 71 | ElseIf Len(stateTRTS) &gt; 0 And HasNum(ws, s + 3, C_D) And diam &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| ApplyVacuumMode | 91 · 94 | For r = s + 2 To s + 3 | Предел, коэффициент, условие применимости или вычислительное правило |
| ApplyVacuumMode | 96–97 · 99 | .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="0.0001", Formula2:="0.9999" | Предел, коэффициент, условие применимости или вычислительное правило |
| ApplyVacuumMode | 100–101 · 103 | .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlGreaterEqual, Formula1:="0" | Предел, коэффициент, условие применимости или вычислительное правило |
| MediumStateToTRTS | 115 · 118 | Case "Г": MediumStateToTRTS = "Газ/Пар" | Предел, коэффициент, условие применимости или вычислительное правило |
| MediumStateToTRTS | 116 · 119 | Case "Ж": MediumStateToTRTS = "Жидкость" | Предел, коэффициент, условие применимости или вычислительное правило |
| MediumStateToTRTS | 117 · 120 | Case "ГЖ": MediumStateToTRTS = "Газ/Пар" | Предел, коэффициент, условие применимости или вычислительное правило |
| MediumStateToTRTS | 118 · 121 | Case "ВАКУУМ": MediumStateToTRTS = "Газ/Пар" | Предел, коэффициент, условие применимости или вычислительное правило |
| MediumStateToTRTS | 119 · 122 | Case Else: MediumStateToTRTS = "" | Предел, коэффициент, условие применимости или вычислительное правило |
| CategoryGOST | 129 · 132 | vac = IIf(vacuum, "Да", "Нет") | Условие и результат нормативной классификации |
| CategoryGOST | 130 · 133 | res = "" | Условие и результат нормативной классификации |
| CategoryGOST | 132 · 135 | If g = "А(А)" Then | Условие и результат нормативной классификации |
| CategoryGOST | 133 · 136 | res = "I" | Условие и результат нормативной классификации |
| CategoryGOST | 134 · 137 | ElseIf g = "А(Б)" Then | Условие и результат нормативной классификации |
| CategoryGOST | 135 · 138 | If (press &gt; 2.5) Or (temp &gt; 300) Or (temp &lt; -40) Or (vac = "Да" And press &lt; 0.08) Then res = "I" Else res = "II" | Условие и результат нормативной классификации |
| CategoryGOST | 136 · 139 | ElseIf g = "Б(А)" Then | Условие и результат нормативной классификации |
| CategoryGOST | 137 · 140 | If (press &gt; 2.5) Or (temp &gt; 300) Or (temp &lt; -40) Or (vac = "Да" And press &lt;= 0.08) Then res = "I" Else res = "II" | Условие и результат нормативной классификации |
| CategoryGOST | 138 · 141 | ElseIf g = "Б(Б)" Then | Условие и результат нормативной классификации |
| CategoryGOST | 139 · 142 | If (press &gt; 2.5) Or (temp &gt; 300) Or (temp &lt; -40) Or (vac = "Да" And press &lt;= 0.08) Then | Условие и результат нормативной классификации |
| CategoryGOST | 140 · 143 | res = "I" | Условие и результат нормативной классификации |
| CategoryGOST | 141 · 144 | ElseIf ((press &gt; 1.6 And press &lt;= 2.5) Or (temp &gt;= 121 And temp &lt;= 300)) Or (vac = "Да" And press &gt; 0.08) Then | Условие и результат нормативной классификации |
| CategoryGOST | 142 · 145 | res = "II" | Условие и результат нормативной классификации |
| CategoryGOST | 144 · 147 | res = "III" | Условие и результат нормативной классификации |
| CategoryGOST | 146 · 149 | ElseIf g = "Б(В)" Then | Условие и результат нормативной классификации |
| CategoryGOST | 147 · 150 | If (press &gt; 6.3) Or (temp &gt; 350) Or (temp &lt; -40) Or (vac = "Да" And press &lt; 0.003) Then | Условие и результат нормативной классификации |
| CategoryGOST | 148 · 151 | res = "I" | Условие и результат нормативной классификации |
| CategoryGOST | 149 · 152 | ElseIf ((press &gt; 2.5 And press &lt;= 6.3) Or (vac = "Да" And (press &gt;= 0.003 And press &lt;= 0.08)) Or (temp &gt;= 250 And temp &lt;= 350)) Then | Условие и результат нормативной классификации |
| CategoryGOST | 150 · 153 | res = "II" | Условие и результат нормативной классификации |
| CategoryGOST | 151 · 154 | ElseIf ((press &gt; 1.6 And press &lt;= 2.5) And (temp &gt;= 120 And temp &lt; 250)) Or (vac = "Да" And press &gt; 0.08 And temp &gt;= -40 And temp &lt; 250) Then | Условие и результат нормативной классификации |
| CategoryGOST | 152 · 155 | res = "III" | Условие и результат нормативной классификации |
| CategoryGOST | 154 · 157 | res = "IV" | Условие и результат нормативной классификации |
| CategoryGOST | 156 · 159 | ElseIf g = "В" Then | Условие и результат нормативной классификации |
| CategoryGOST | 157 · 160 | If (press &gt; 6.3) Or (temp &gt; 450) Or (temp &lt; -60) Or (vac = "Да" And press &lt; 0.003) Then | Условие и результат нормативной классификации |
| CategoryGOST | 158 · 161 | res = "I" | Условие и результат нормативной классификации |
| CategoryGOST | 159 · 162 | ElseIf (vac = "Да" And press &gt;= 0.003 And press &lt;= 0.08) Or (temp &gt;= 350 And temp &lt;= 450) Then | Условие и результат нормативной классификации |
| CategoryGOST | 160 · 163 | res = "II" | Условие и результат нормативной классификации |
| CategoryGOST | 161–163 · 164 | ElseIf (press &gt; 2.5 And press &lt;= 6.3) Or (temp &gt;= 250 And temp &lt; 350) Or (((press &gt; 0 And press &lt;= 1.6) Or (vac = "Да" And press &gt; 0.08)) And (temp &gt;= -60 And temp &lt; -40)) Or (temp &gt;= -60 And temp &lt; -40) Then | Условие и результат нормативной классификации |
| CategoryGOST | 164 · 167 | res = "III" | Условие и результат нормативной классификации |
| CategoryGOST | 165 · 168 | ElseIf (press &gt; 1.6 And press &lt;= 2.5) Or (temp &gt; 120 And temp &lt; 250) Then | Условие и результат нормативной классификации |
| CategoryGOST | 166 · 169 | res = "IV" | Условие и результат нормативной классификации |
| CategoryGOST | 167 · 170 | ElseIf ((press &gt; 0 And press &lt;= 1.6) Or (vac = "Да" And press &gt;= 0.08)) And (temp &gt;= -40 And temp &lt;= 120) Then | Условие и результат нормативной классификации |
| CategoryGOST | 168 · 171 | res = "V" | Условие и результат нормативной классификации |
| CategoryTRTS | 178 · 181 | res = "" | Условие и результат нормативной классификации |
| CategoryTRTS | 180 · 183 | If stateTRTS = "Газ/Пар" Then | Условие и результат нормативной классификации |
| CategoryTRTS | 181 · 184 | If grp = "1" Then | Условие и результат нормативной классификации |
| CategoryTRTS | 182 · 185 | If (diam &gt; 25 And diam &lt;= 100) And (press &gt; 0.05 And press &lt;= 1) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 183 · 186 | res = "1" | Условие и результат нормативной классификации |
| CategoryTRTS | 184 · 187 | ElseIf (diam &gt; 25 And diam &lt;= 100) And (prod &lt;= 100) And (press &gt; 1 And press &lt;= 3.5) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 185 · 188 | res = "1" | Условие и результат нормативной классификации |
| CategoryTRTS | 186 · 189 | ElseIf (diam &gt; 100 And diam &lt;= 350) And (press &gt; 0.05 And press &lt;= 1) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 187 · 190 | res = "2" | Условие и результат нормативной классификации |
| CategoryTRTS | 188 · 191 | ElseIf (diam &gt; 25 And diam &lt;= 350) And (prod &gt; 100 And prod &lt;= 350) And (press &gt; 1 And press &lt;= 3.5) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 189 · 192 | res = "2" | Условие и результат нормативной классификации |
| CategoryTRTS | 190 · 193 | ElseIf (diam &gt; 25 And diam &lt;= 100) And (press &gt; 3.5) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 191 · 194 | res = "2" | Условие и результат нормативной классификации |
| CategoryTRTS | 192 · 195 | ElseIf (diam &gt; 350) And (press &gt; 0.05 And press &lt;= 1) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 193 · 196 | res = "3" | Условие и результат нормативной классификации |
| CategoryTRTS | 194 · 197 | ElseIf (diam &gt; 100 And diam &lt;= 350) And (prod &gt; 350) And (press &gt; 1 And press &lt;= 3.5) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 195 · 198 | res = "3" | Условие и результат нормативной классификации |
| CategoryTRTS | 196 · 199 | ElseIf (diam &gt; 100) And (press &gt; 3.5) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 197 · 200 | res = "3" | Условие и результат нормативной классификации |
| CategoryTRTS | 199 · 202 | res = "не кат." | Условие и результат нормативной классификации |
| CategoryTRTS | 201 · 204 | ElseIf grp = "2" Then | Условие и результат нормативной классификации |
| CategoryTRTS | 202 · 205 | If (diam &gt; 32) And (prod &gt; 100 And prod &lt;= 350) And (press &gt; 0.05 And press &lt;= 3.2) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 203 · 206 | res = "1" | Условие и результат нормативной классификации |
| CategoryTRTS | 204 · 207 | ElseIf (diam &gt;= 32 And diam &lt;= 100) And (press &gt; 3.2) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 205 · 208 | res = "1" | Условие и результат нормативной классификации |
| CategoryTRTS | 206 · 209 | ElseIf (diam &gt; 100) And (prod &gt; 350 And prod &lt;= 500) And (press &gt; 0.05 And press &lt;= 3.2) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 207 · 210 | res = "2" | Условие и результат нормативной классификации |
| CategoryTRTS | 208 · 211 | ElseIf (diam &gt; 100 And diam &lt;= 250) And (press &gt; 3.2) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 209 · 212 | res = "2" | Условие и результат нормативной классификации |
| CategoryTRTS | 210 · 213 | ElseIf (diam &gt; 250) And (press &gt; 3.2) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 211 · 214 | res = "3" | Условие и результат нормативной классификации |
| CategoryTRTS | 212 · 215 | ElseIf (diam &gt; 250) And (prod &gt; 500) And (press &gt; 0.05 And press &lt;= 3.2) Then | Условие и результат нормативной классификации |
| CategoryTRTS | 213 · 216 | res = "3" | Условие и результат нормативной классификации |
| CategoryTRTS | 215 · 218 | res = "не кат." | Условие и результат нормативной классификации |
| CategoryTRTS | 218 · 221 | ElseIf stateTRTS = "Жидкость" Then | Условие и результат нормативной классификации |
| CategoryTRTS | 219 · 222 | If grp = "1" Then | Условие и результат нормативной классификации |
| CategoryTRTS | 220 · 223 | If diam &lt;= 25 Then | Условие и результат нормативной классификации |
| CategoryTRTS | 221 · 224 | res = "не кат." | Условие и результат нормативной классификации |
| CategoryTRTS | 222 · 225 | ElseIf press &gt;= 0.05 And press &lt;= 1 And prod &gt; 200 Then | Условие и результат нормативной классификации |
| CategoryTRTS | 223 · 226 | res = "1" | Условие и результат нормативной классификации |
| CategoryTRTS | 224 · 227 | ElseIf press &gt; 1 And press &lt;= 8 And prod &gt; 200 Then | Условие и результат нормативной классификации |
| CategoryTRTS | 225 · 228 | res = "2" | Условие и результат нормативной классификации |
| CategoryTRTS | 226 · 229 | ElseIf press &gt; 8 And press &lt;= 50 And prod &gt; 350 Then | Условие и результат нормативной классификации |
| CategoryTRTS | 227 · 230 | res = "2" | Условие и результат нормативной классификации |
| CategoryTRTS | 228 · 231 | ElseIf press &gt; 50 Then | Условие и результат нормативной классификации |
| CategoryTRTS | 229 · 232 | res = "3" | Условие и результат нормативной классификации |
| CategoryTRTS | 231 · 234 | res = "не кат." | Условие и результат нормативной классификации |
| CategoryTRTS | 233 · 236 | ElseIf grp = "2" Then | Условие и результат нормативной классификации |
| CategoryTRTS | 234 · 237 | If diam &lt;= 200 Then | Условие и результат нормативной классификации |
| CategoryTRTS | 235 · 238 | res = "не кат." | Условие и результат нормативной классификации |
| CategoryTRTS | 236 · 239 | ElseIf press &gt; 1 And press &lt;= 30 And prod &gt; 300 Then | Условие и результат нормативной классификации |
| CategoryTRTS | 237 · 240 | res = "1" | Условие и результат нормативной классификации |
| CategoryTRTS | 238 · 241 | ElseIf press &gt; 50 Then | Условие и результат нормативной классификации |
| CategoryTRTS | 239 · 242 | res = "2" | Условие и результат нормативной классификации |
| CategoryTRTS | 241 · 244 | res = "не кат." | Условие и результат нормативной классификации |
| ParseClassGOST | 270 · 273 | If p &gt; 0 Then ParseClassGOST = Trim$(Left$(s, p - 1)) Else ParseClassGOST = Trim$(s) | Предел, коэффициент, условие применимости или вычислительное правило |
| ParseClassTRTS | 276 · 279 | If p &gt; 0 Then ParseClassTRTS = Trim$(Left$(s, p - 1)) Else ParseClassTRTS = Trim$(s) | Предел, коэффициент, условие применимости или вычислительное правило |
| ToDbl | 287 · 290 | If IsNumeric(v) Then ToDbl = CDbl(v) Else ToDbl = val(Replace(Trim$(CStr(v)), ",", ".")) | Предел, коэффициент, условие применимости или вычислительное правило |
| LoadDnMap | 294 · 297 | r = 1 | Предел, коэффициент, условие применимости или вычислительное правило |
| LoadDnMap | 295 · 298 | Do While r &lt;= 500 | Предел, коэффициент, условие применимости или вычислительное правило |
| LoadDnMap | 299 · 302 | If Err.Number &lt;&gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| LoadDnMap | 305 · 308 | If IsEmpty(dv) Or Len(Trim$(CStr(dv))) = 0 Then Exit Do | Предел, коэффициент, условие применимости или вычислительное правило |
| LoadDnMap | 313 · 316 | r = r + 1 | Предел, коэффициент, условие применимости или вычислительное правило |
| DnFromD | 323 · 326 | Err.Raise vbObjectError + 718, , "В tD отсутствует точное соответствие для D=" & NumTxt(d) | Точное соответствие D и DN и применимость к типу |
| MaxPipeDN | 336 · 339 | For r = s + 1 To e | Предел, коэффициент, условие применимости или вычислительное правило |
| MaxPipeDN | 338 · 341 | If dn &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| MaxPipeDN | 340 · 343 | t = UCase$(Trim$(CStr(ws.Cells(r, modLayout.col("Тип")).value))) | Предел, коэффициент, условие применимости или вычислительное правило |
| MaxPipeDN | 341 · 344 | If Left$(t, 4) = "PIPE" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| MaxPipeDN | 346 · 349 | If pipeMax &gt; 0 Then MaxPipeDN = pipeMax Else MaxPipeDN = anyMax | Предел, коэффициент, условие применимости или вычислительное правило |
| RowDN | 352 · 355 | If Left$(CStr(ws.Cells(r, modLayout.col("Тип")).Value2), 4) = "SUP_" Then Exit Function | Точное соответствие D и DN и применимость к типу |
| RowDN | 355 · 358 | If CDbl(v) &gt; 0 Then RowDN = CDbl(v): Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| RowDN | 360 · 363 | If d &gt; 0 Then RowDN = DnFromD(d) | Предел, коэффициент, условие применимости или вычислительное правило |

### modDB

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| CatalogData | 406 · 409 | Case "@Area": v = 4# * Atn(1#) * diameter / 1000# | Расчётное правило для массы или геометрии и условия его применения |
| CatalogData | 407 · 410 | Case "@Volume": v = Atn(1#) * ((diameter - 2# * CDbl(result(i, 2))) / 1000#) ^ 2 | Расчётное правило для массы или геометрии и условия его применения |
| ExactCatalogDN | 456 · 459 | If CDbl(SprVal("tD", i, 1)) = diameter Then | Точное соответствие D и DN и применимость к типу |
| ExactCatalogDN | 457 · 460 | ExactCatalogDN = SprVal("tD", i, 2) | Точное соответствие D и DN и применимость к типу |

### modEngineFittings

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| WriteElbowEx | 46 · 49 | ws.Cells(r, col("КлючБазы")).value = code & "&#124;" & NumKey(d) & "&#124;" & NumKey(s) & "&#124;90" | Ограничение или коэффициент, влияющий на инженерный результат |

### modEngineSupports

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 4 · 7 | Private Const KH_STOPS As Long = 4 | Расчётное правило для массы или геометрии и условия его применения |
| Объявления | 5 · 8 | Private Const HB_STOPS As Long = 2 | Расчётное правило для массы или геометрии и условия его применения |
| WriteSupport | 67 · 70 | If sCode = "SUP_KH" And fixed Then mass = mass + KH_STOPS * SupportStopMass(CDbl(d)) | Расчётное правило для массы или геометрии и условия его применения |
| WriteSupport | 68–69 · 71 | If sCode = "SUP_HB" And (baseExec = "Б" Or baseExec = "Г") Then mass = mass + HB_STOPS * SupportStopMass(CDbl(d)) | Расчётное правило для массы или геометрии и условия его применения |

### modLayoutPressure

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SetTestFormulas | 24 · 27 | densityRule = TestPressureFormula(testRef, "ROUNDUP(ROUND(" & workingRef & ",12),2)", workingRef) | Предел, коэффициент, условие применимости или вычислительное правило |
| SetTestFormulas | 25 · 28 | tightRule = TestPressureFormula(tightRef, "ROUNDUP(ROUND(" & workingRef & ",12),2)", workingRef) | Предел, коэффициент, условие применимости или вычислительное правило |
| TestPressureFormula | 37 · 40 | If Len(pressureRef) &gt; 0 Then disabled = "OR(" & disabled & "," & pressureRef & "="""")" | Предел, коэффициент, условие применимости или вычислительное правило |
| TestPressureFormula | 38 · 41 | TestPressureFormula = "=IF(" & disabled & ",""""," & expression & ")" | Предел, коэффициент, условие применимости или вычислительное правило |
| SetPressureCell | 44 · 47 | Case "", "(не проводить)" | Предел, коэффициент, условие применимости или вычислительное правило |
| ПересчитатьИспытания | 58 · 61 | Const WARNING_TITLE As String = "Нет корректных данных для расчёта пробного давления" | Предел, коэффициент, условие применимости или вычислительное правило |
| ПересчитатьИспытания | 63 · 66 | If Len(page) + Len(reason) &gt; 900 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| ПересчитатьИспытания | 67 · 70 | If Len(page) &gt; 0 Then page = page & vbCrLf | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalculateTestPressures | 87 · 90 | For r = 1 To LastUsedRow() | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalculateTestPressures | 88 · 91 | If CStr(ws.Cells(r, MARKCOL).value) = "SEC" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalculateTestPressures | 91 · 94 | If Not SectionIsVacuum(r) And ws.Cells(r + 3, 5).HasFormula Then | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalculateTestPressures | 98 · 101 | ElseIf CDbl(designPressure) &lt; 0# Then | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalculateTestPressures | 101 · 104 | ws.Cells(r + 3, 5).Formula = TrialStrengthFormula(r, "D" & (r + 3), minRatio) | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalculateTestPressures | 103 · 106 | If Len(missing) &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalculateTestPressures | 105 · 108 | If Len(sectionName) &gt; 0 Then sectionName = sectionName & ", " | Предел, коэффициент, условие применимости или вычислительное правило |
| RecalculateTestPressures | 106 · 109 | If Len(summary) &gt; 0 Then summary = summary & vbCrLf | Предел, коэффициент, условие применимости или вычислительное правило |
| TrialStrengthFormula | 124–125 · 127 | Private Function TrialStrengthFormula(ByVal s As Long, ByVal designRef As String, Optional ByVal minRatio As Double = 0) As String | Предел, коэффициент, условие применимости или вычислительное правило |
| TrialStrengthFormula | 127 · 130 | If minRatio &lt;= 0# Then | Предел, коэффициент, условие применимости или вычислительное правило |
| TrialStrengthFormula | 129 · 132 | TrialStrengthFormula = "=""""" | Предел, коэффициент, условие применимости или вычислительное правило |
| TrialStrengthFormula | 132–133 · 135 | expression = "ROUNDUP(ROUND(MAX(0.2,1.43*" & designRef & ",1.25*" & designRef & "*" & Trim$(Str$(minRatio)) & "),12),2)" | Формула давления и согласованное округление |
| TrialStrengthFormula | 134 · 137 | expression = "IF(ISNUMBER(" & designRef & "),IF(" & designRef & "&gt;=0," & expression & ",""""),"""")" | Формула давления и согласованное округление |
| TrialStrengthFormula | 135 · 138 | TrialStrengthFormula = TestPressureFormula("$E$" & (s + 2), expression, designRef) | Предел, коэффициент, условие применимости или вычислительное правило |

### modLayoutWelds

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| AddDN | 9 · 12 | If v &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| PosDN | 21 · 24 | If d &gt; 0 Then PosDN = modCategory.DnFromD(d) | Предел, коэффициент, условие применимости или вычислительное правило |
| PosDN | 26 · 29 | If CDbl(v) &gt; 0 Then PosDN = CDbl(v): Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PosDN | 31 · 34 | If d &gt; 0 Then PosDN = modCategory.DnFromD(d) | Предел, коэффициент, условие применимости или вычислительное правило |
| SectionDiameters | 44 · 47 | If CStr(ws.Cells(h, MARKCOL).value) = "HDR" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| SectionDiameters | 46 · 49 | For r = h + 1 To e | Предел, коэффициент, условие применимости или вычислительное правило |
| SectionDiameters | 47 · 50 | If Len(Trim$(CStr(ws.Cells(r, col("Наименование")).value))) &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| SectionDiameters | 48 · 51 | t = UCase$(Trim$(CStr(ws.Cells(r, col("Тип")).value))) | Предел, коэффициент, условие применимости или вычислительное правило |
| SectionDiameters | 58 · 61 | If n &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| WeldedType | 82 · 85 | If Left$(c, 4) = "PIPE" Then WeldedType = True: Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| WeldedType | 84 · 87 | Case "ELBOW", "ELBOW_1DN", "TEE", "TRANS", "CAP", "FLANGE" | Применимость инженерной методики к типу |
| WeldedType | 86 · 89 | Case "VALVE", "GATE_VALVE_FL", "CHECK_VALVE_F" | Применимость инженерной методики к типу |
| HasCompanionFlanges | 97 · 100 | If Err.Number = 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| HasCompanionFlanges | 98 · 101 | If UBound(p) &gt;= 12 Then HasCompanionFlanges = (p(12) = "1") | Предел, коэффициент, условие применимости или вычислительное правило |
| ОбновитьСтыкиУчастка | 109 · 112 | If CStr(ws.Cells(s, MARKCOL).value) &lt;&gt; "SEC" Then Exit Sub | Предел, коэффициент, условие применимости или вычислительное правило |
| ОбновитьСтыкиУчастка | 115 · 118 | c = JNT_FIRST + i * 2 | Предел, коэффициент, условие применимости или вычислительное правило |
| ОбновитьСтыкиУчастка | 118 · 121 | If CDbl(v) &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| ОбновитьСтыкиУчастка | 142 · 145 | c = JNT_FIRST + (i - 1) * 2 | Предел, коэффициент, условие применимости или вычислительное правило |
| ФорматМатрицыСтыков | 172 · 175 | lastCol = JNT_FIRST + n * 2 - 1 | Предел, коэффициент, условие применимости или вычислительное правило |
| ФорматМатрицыСтыков | 175 · 178 | c = JNT_FIRST + (i - 1) * 2 | Предел, коэффициент, условие применимости или вычислительное правило |
| ФорматМатрицыСтыков | 196–197 · 199 | ws.Range(ws.Cells(s, 10), ws.Cells(s + 2, lastCol)).BorderAround LineStyle:=xlContinuous, Weight:=xlMedium | Предел, коэффициент, условие применимости или вычислительное правило |
| SetNumDV | 203–204 · 206 | .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlGreaterEqual, Formula1:="0" | Предел, коэффициент, условие применимости или вычислительное правило |
| ПроверитьСтыкиУчастка | 223 · 226 | c = JNT_FIRST + i * 2 | Предел, коэффициент, условие применимости или вычислительное правило |
| ПроверитьСтыкиУчастка | 226 · 229 | If CDbl(dn) &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| ПроверитьСтыкиУчастка | 232 · 235 | If ang &gt; tot Then bad = True: msg = msg & "DN" & dn & ": угловых больше, чем всего" & vbCrLf | Предел, коэффициент, условие применимости или вычислительное правило |
| ПроверитьСтыкиУчастка | 233 · 236 | If gar &gt; tot Then bad = True: msg = msg & "DN" & dn & ": гарантийных больше, чем всего" & vbCrLf | Предел, коэффициент, условие применимости или вычислительное правило |
| ПроверитьСтыкиУчастка | 234 · 237 | If gau &gt; ang Or gau &gt; gar Then bad = True: msg = msg & "DN" & dn & ": гарантийных угловых больше, чем угловых или гарантийных" & vbCrLf | Предел, коэффициент, условие применимости или вычислительное правило |
| ПроверитьСтыкиУчастка | 243 · 246 | If showMsg And Len(msg) &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |

### modPaint

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 5 · 8 | Public Const GAS_MARKERS As String = "природный газ,природный_газ,ПГ" | Предел, коэффициент, условие применимости или вычислительное правило |
| Объявления | 8 · 11 | Public Const PAINT_NAME_1 As String = "Поверхность под окраску эмалью (серый), трубопроводы без изоляции, м2" | Предел, коэффициент, условие применимости или вычислительное правило |
| Объявления | 9 · 12 | Public Const PAINT_NAME_2 As String = "Поверхность под окраску эмалью (жёлтый), трубопроводы природного газа без изоляции, м2" | Предел, коэффициент, условие применимости или вычислительное правило |
| Объявления | 10 · 13 | Public Const PAINT_NAME_3 As String = "Поверхность под грунтовку, трубопроводы в изоляции, м2" | Предел, коэффициент, условие применимости или вычислительное правило |
| IsGasFlow | 20 · 23 | If Len(Trim$(arr(i))) &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| IsGasFlow | 21 · 24 | If InStr(f, UCase$(Trim$(arr(i)))) &gt; 0 Then IsGasFlow = True: Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintableCode | 29 · 32 | If Left$(c, 4) = "PIPE" Then PaintableCode = True: Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintableCode | 31 · 34 | Case "ELBOW", "ELBOW_1DN", "TEE", "TRANS", "CAP": PaintableCode = True | Применимость инженерной методики к типу |
| ElbowRadiusMm | 42 · 45 | If CStr(BVal(i, 7)) = key Then ElbowRadiusMm = CDbl(BVal(i, 9)): Exit Function | Расчётное правило для массы или геометрии и условия его применения |
| NomDN | 57 · 60 | If CDbl(v) &gt; 0 Then NomDN = CDbl(v): Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| NomDN | 61 · 64 | If CDbl(v) &gt; 0 Then NomDN = CDbl(v): Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| StoredLenM | 70 · 73 | If CDbl(v) &gt; 0 Then StoredLenM = CDbl(v) / 1000# | Предел, коэффициент, условие применимости или вычислительное правило |
| TeeMainLenM | 78 · 81 | If rr &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| TeeMainLenM | 81 · 84 | If f &gt; 0 Then TeeMainLenM = 2# * f / 1000#: Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| ElbowAngle | 91 · 94 | If CDbl(v) &gt; 0 Then ElbowAngle = CDbl(v): Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 103 · 106 | If Not PaintableCode(code) Or Len(LocalNonstandardType(ws, r)) &gt; 0 Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 105 · 108 | If q &lt;= 0 Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 106 · 109 | dM = OuterD(r) / 1000# | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 107 · 110 | If dM &lt;= 0 Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 109 · 112 | If Left$(code, 4) = "PIPE" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 111 · 114 | If un &lt;&gt; "м" Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 113 · 116 | ElseIf Left$(code, 5) = "ELBOW" Then | Применимость инженерной методики к типу |
| PaintAreaOfRow | 114 · 117 | dnM = ElbowRadiusMm(ws, r, code) / 1000# | Расчётное правило для массы или геометрии и условия его применения |
| PaintAreaOfRow | 115 · 118 | If dnM &lt;= 0 Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 119 · 122 | ElseIf code = "TEE" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 121 · 124 | If L &lt;= 0 Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 123 · 126 | ElseIf code = "TRANS" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 125 · 128 | If L &lt;= 0 Then missing = True: Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 127 · 130 | ElseIf code = "CAP" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 129 · 132 | If L &lt;= 0 Then missing = True: Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| PaintAreaOfRow | 130 · 133 | PaintAreaOfRow = (PI * dM * L + PI * dM * dM / 4#) * q | Предел, коэффициент, условие применимости или вычислительное правило |
| SectionPaintAreas | 141 · 144 | If CStr(ws.Cells(h, MARKCOL).value) &lt;&gt; "HDR" Then SectionPaintAreas = a: Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| SectionPaintAreas | 147 · 150 | For r = h + 1 To e | Предел, коэффициент, условие применимости или вычислительное правило |
| SectionPaintAreas | 150 · 153 | If miss Then missingRows = missingRows + 1 | Предел, коэффициент, условие применимости или вычислительное правило |
| SectionPaintAreas | 151 · 154 | If area &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| TotalPaintAreas | 169 · 172 | For r = 1 To LastUsedRow() | Предел, коэффициент, условие применимости или вычислительное правило |
| TotalPaintAreas | 170 · 173 | If CStr(ws.Cells(r, MARKCOL).value) = "SEC" Then | Предел, коэффициент, условие применимости или вычислительное правило |

### modTestPressure

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SteelKey | 33 · 36 | If Left$(st, 6) = "СТАЛЬ " Then st = Trim$(Mid$(st, 7)) | Предел, коэффициент, условие применимости или вычислительное правило |
| NumberOK | 40 · 43 | If Len(Trim$(CStr(v))) = 0 Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| LoadStressData | 74 · 77 | If StrComp(w.FullName, path, vbTextCompare) = 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| LoadStressData | 85–86 · 88 | mProfiles = ReadStressTable(wb, "tStressProfiles", "Код&#124;Тип&#124;Сталь&#124;НД&#124;Группа&#124;Размер&#124;S от (искл.)&#124;S до (вкл.)&#124;Кривая&#124;Статус&#124;nт&#124;nв&#124;Вид текучести&#124;t max&#124;Источник&#124;Условия&#124;D от (вкл.)&#124;D до (вкл.)") | Обработка данных расчётного профиля |
| LoadStressData | 87–88 · 90 | mValues = ReadStressTable(wb, "tStressValues", "Кривая&#124;Температура&#124;Характеристика&#124;МПа&#124;Источник") | Обработка данных расчётного профиля |
| CurveAt | 120 · 123 | If y &lt;= 0# Or seen.Exists(x) Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| ProfileStress | 145 · 148 | sigma = 0# | Допустимое сочетание вида характеристики и коэффициентов профиля |
| ProfileStress | 154 · 157 | Case "RE" | Допустимое сочетание вида характеристики и коэффициентов профиля |
| ProfileStress | 155 · 158 | If nt &lt;&gt; 1.5 Or nv &lt;&gt; 2.4 Then Exit Function | Допустимое сочетание вида характеристики и коэффициентов профиля |
| ProfileStress | 156 · 159 | Case "RP1,0" | Допустимое сочетание вида характеристики и коэффициентов профиля |
| ProfileStress | 157 · 160 | If nt &lt;&gt; 1.5 Or nv &lt;&gt; 3# Then Exit Function | Допустимое сочетание вида характеристики и коэффициентов профиля |
| ProfileStress | 158 · 161 | Case "RP0,2" | Допустимое сочетание вида характеристики и коэффициентов профиля |
| ProfileStress | 159 · 162 | If nt &lt;&gt; 1.3 Or nv &lt;&gt; 3# Then Exit Function | Допустимое сочетание вида характеристики и коэффициентов профиля |
| ProfileStress | 165 · 168 | If Not CurveAt(curve, "RM", t, rm) Then Exit Function | Допустимое сочетание вида характеристики и коэффициентов профиля |
| ProfileStress | 167 · 170 | ProfileStress = (sigma &gt; 0#) | Допустимое сочетание вида характеристики и коэффициентов профиля |
| ProfileRatio | 176 · 179 | ratio = 0#: why = "" | Предел, коэффициент, условие применимости или вычислительное правило |
| ProfileRatio | 177 · 180 | If Len(steel) = 0 Then why = "нет марки материала": Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| ProfileRatio | 182 · 185 | If pGroup = grp Or pGroup = "*" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| ProfileRatio | 188 · 191 | Case "S" | Предел, коэффициент, условие применимости или вычислительное правило |
| ProfileRatio | 192 · 195 | If w &lt;= 0# Or w &lt;= a Or w &gt; b Then GoTo nextProfile | Предел, коэффициент, условие применимости или вычислительное правило |
| ProfileRatio | 193 · 196 | Case "БЕЗ S" | Предел, коэффициент, условие применимости или вычислительное правило |
| ProfileRatio | 208 · 211 | If count + pending &gt; 1 Then why = "несколько подходящих профилей": Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| ProfileRatio | 209 · 212 | If count = 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| ProfileRatio | 210 · 213 | If pending &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| ProfileRatio | 217 · 220 | If Not ProfileStress(match, 20#, cold) Or Not ProfileStress(match, t, hot) Then | Предел, коэффициент, условие применимости или вычислительное правило |
| IsPipeCode | 227 · 230 | Case "PIPE_SMLS", "PIPE_SMLS_CD", "PIPE_WELD": IsPipeCode = True | Применимость инженерной методики к типу |
| RowRatio | 235 · 238 | ratio = 0#: why = "" | Предел, коэффициент, условие применимости или вычислительное правило |
| RowRatio | 236 · 239 | If TextKey(ws.Cells(r, col("Статус")).Value2) &lt;&gt; "ОК" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| RowRatio | 247 · 250 | If thickness &lt;= 0# Or diameter &lt;= 2# * thickness Then | Предел, коэффициент, условие применимости или вычислительное правило |
| RowRatio | 252 · 255 | If k &lt;= 0 Then why = "типоразмера нет в каталоге труб": Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| RowRatio | 253 · 256 | If code = "PIPE_WELD" Then | Применимость инженерной методики к типу |
| RowRatio | 258 · 261 | If Len(nd) = 0 Or nd = "-" Then why = "не определен норматив трубы": Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 269 · 272 | If ws Is Nothing Then missing = "не передан лист": Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 271 · 274 | If Not (ws Is target) Then missing = "неверный лист расчета": Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 280 · 283 | If Not NumberOK(v) Then missing = "нет расчетной температуры": Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 281 · 284 | t = Application.Max(20#, CDbl(v)) | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 283 · 286 | For r = s + 5 To last | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 284 · 287 | If IsError(ws.Cells(r, 2).Value2) Or IsError(ws.Cells(r, col("Тип")).Value2) Then | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 290 · 293 | If Len(positionName) = 0 And Len(code) = 0 Then GoTo nextRow | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 292 · 295 | If Len(code) &gt; 0 And Left$(code, 5) &lt;&gt; "PIPE_" Then GoTo nextRow | Применимость инженерной методики к типу |
| TrySectionStressRatio | 293 · 296 | If Len(code) = 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 295 · 298 | If Len(why) &gt; 0 And NonstandardGroup(why) &lt;&gt; NonstandardGroup("Труба") Then GoTo nextRow | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 297 · 300 | If Len(code) &gt; 0 And Not IsPipeCode(code) Then | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 301 · 304 | If Len(positionName) = 0 Or Len(code) = 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 304 · 307 | If candidate = 0# Or ratio &lt; candidate Then candidate = ratio | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 309 · 312 | If n = 1 Then missing = "стр. " & r & ": " & why | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 312 · 315 | If n &gt; 1 Then missing = missing & "; еще строк: " & (n - 1) | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 313 · 316 | If n = 0 And candidate &lt;= 0# Then missing = "нет учитываемых труб" | Предел, коэффициент, условие применимости или вычислительное правило |
| TrySectionStressRatio | 314 · 317 | If Len(missing) = 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |

### modValveMass

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| MassAsk | 260 · 263 | limits = IIf(i = 1, 2#, 1.5) | Ограничение или коэффициент, влияющий на инженерный результат |
| MassAsk | 261 · 264 | If calc(i) &gt; 0 And (amount &lt; calc(i) * 0.5 Or amount &gt; calc(i) * limits) Then | Ограничение или коэффициент, влияющий на инженерный результат |
| ValveDriveMass | 293 · 296 | If driveMode = 1 And (dn &lt; 150 Or code = "VALVE_M") Then Exit Function | Допуск редуктора по DN и типу соединения |

### modWorkData

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| LengthsOfPosition | 19 · 22 | If Len(Trim$(CStr(ws.Cells(r, col("Наименование")).Value2))) = 0 Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 21 · 24 | If modSort.IsOutsideBase(code, CStr(ws.Cells(r, col("Статус")).Value2)) Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 22 · 25 | If Len(LocalNonstandardType(ws, r)) &gt; 0 Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 24 · 27 | If quantity &lt;= 0 Then Exit Function | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 30 · 33 | Case "PIPE_SMLS", "PIPE_SMLS_CD", "PIPE_WELD" | Применимость инженерной методики к типу |
| LengthsOfPosition | 34 · 37 | Case "ELBOW", "ELBOW_1DN" | Применимость инженерной методики к типу |
| LengthsOfPosition | 37 · 40 | Case "TEE" | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 41 · 44 | Case "TRANS", "CAP" | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 43 · 46 | If code = "CAP" And sizeMm = 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 49 · 52 | Case "FLANGE" | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 53 · 56 | Case "BLIND_INT" | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 58 · 61 | Case "BLIND_FL" | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 61 · 64 | If Len(blindSurface) &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 67 · 70 | Case "VALVE", "VALVE_M", "GATE_VALVE_FL", "CHECK_VALVE_F" | Применимость инженерной методики к типу |
| LengthsOfPosition | 70 · 73 | If sizeMm = 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 74 · 77 | If sizeMm &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 75 · 78 | result.ValveAssemblyM = sizeMm / 1000# | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 76 · 79 | If code &lt;&gt; "VALVE_M" Then | Применимость инженерной методики к типу |
| LengthsOfPosition | 77–78 · 80 | result.ValveAssemblyM = result.ValveAssemblyM + ValveAccessoriesMm(dn, pn, CStr(ws.Cells(r, col("ПарамАрм")).Value2), r, result.blindFlangeOmitted) / 1000# | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 85 · 88 | result.UnitM = sizeMm / 1000# | Предел, коэффициент, условие применимости или вычислительное правило |
| LengthsOfPosition | 89 · 92 | If result.ValveAssemblyM &gt; 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| SectionConstructionLengths | 105 · 108 | If CStr(ShSv().Cells(h, MARKCOL).Value2) &lt;&gt; "HDR" Then Exit Sub | Предел, коэффициент, условие применимости или вычислительное правило |
| SectionConstructionLengths | 107 · 110 | For r = h + 1 To BlockEnd(h) | Предел, коэффициент, условие применимости или вычислительное правило |
| ElbowLengthMm | 118 · 121 | ElbowLengthMm = ElbowRadiusMm(ws, r, code) * angle * (4# * Atn(1#) / 180#) | Расчётное правило для массы или геометрии и условия его применения |
| FlangeLengthMm | 135 · 138 | If flangeType = "1" Then flangeType = "01" | Предел, коэффициент, условие применимости или вычислительное правило |
| ValveAccessoriesMm | 154 · 157 | If parts(12) = "1" Then flangeType = parts(13) | Предел, коэффициент, условие применимости или вычислительное правило |
| ValveAccessoriesMm | 160 · 163 | If parts(10) = "1" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| ValveAccessoriesMm | 161 · 164 | Select Case UCase$(Trim$(parts(6))) | Предел, коэффициент, условие применимости или вычислительное правило |
| ValveAccessoriesMm | 162 · 165 | Case "B-B" | Предел, коэффициент, условие применимости или вычислительное правило |
| ValveAccessoriesMm | 164 · 167 | Case "E-F" | Предел, коэффициент, условие применимости или вычислительное правило |
| ValveAccessoriesMm | 165 · 168 | If UBound(parts) &gt;= 19 Then assemblyBlindSurface = parts(19) | Предел, коэффициент, условие применимости или вычислительное правило |
| ValveAccessoriesMm | 166 · 169 | If assemblyBlindSurface &lt;&gt; "E" And assemblyBlindSurface &lt;&gt; "F" Then assemblyBlindSurface = "" | Предел, коэффициент, условие применимости или вычислительное правило |
| ValveAccessoriesMm | 168 · 171 | If Len(assemblyBlindSurface) = 0 Then | Предел, коэффициент, условие применимости или вычислительное правило |
| ValveAccessoriesMm | 179 · 182 | If parts(7) = "1" Then | Предел, коэффициент, условие применимости или вычислительное правило |
| ValveAccessoriesMm | 180 · 183 | If parts(8) &lt;&gt; BlindIntExecBase(True) And parts(8) &lt;&gt; BlindIntExecBase(False) Then | Предел, коэффициент, условие применимости или вычислительное правило |
| PositiveNumber | 193 · 196 | If CDbl(v) &gt; 0 Then PositiveNumber = CDbl(v) | Предел, коэффициент, условие применимости или вычислительное правило |

## 3. Необходимо оставить в программном коде

### frmBlindFl

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | FillFromTable Me.cboSteel, "tSteels", 1 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 18 · 21 | SelIf Me.cboDN, NumTxt0(ws.Cells(r, col("DN")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 20 · 23 | SelIf Me.cboPN, NumTxt0(ws.Cells(r, col("PN")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 22 · 25 | SelIf Me.cboUpl, CStr(ws.Cells(r, col("УплПов")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 23 · 26 | SelIf Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 24 · 27 | SelIf Me.cboGrK, CStr(ws.Cells(r, col("ГрК")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 30 · 33 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 39 · 42 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 42 · 45 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillPN | 50 · 53 | If Me.cboDN.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| RefillBlindSurfaces | 61 · 64 | If Me.cboUpl.ListIndex &gt;= 0 Then previousSurface = Me.cboUpl.value | Восстановление, проверка или отображение состояния формы |
| RefillBlindSurfaces | 65 · 68 | If Me.cboDN.ListIndex &gt;= 0 And Me.cboPN.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 95–96 · 98 | If Me.cboDN.ListIndex &lt; 0 Or Me.cboPN.ListIndex &lt; 0 Or Me.cboUpl.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Or Me.cboGrK.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 97 · 100 | Me.lblPreview.Caption = "— выберите параметры —" | Техническое состояние формы |
| Preview | 99–100 · 102 | Me.lblPreview.Caption = BlindFlDes(CDbl(Me.cboDN.value), CDbl(Me.cboPN.value), Me.cboUpl.value, 1, Me.cboSteel.value, Me.cboGrK.value) | Техническое состояние формы |
| btnOK_Click | 105–106 · 108 | If Me.cboDN.ListIndex &lt; 0 Or Me.cboPN.ListIndex &lt; 0 Or Me.cboUpl.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Or Me.cboGrK.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 107 · 110 | MsgBox "Выберите DN, PN, уплотн. пов., сталь и группу контроля.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### frmBlindInt

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | FillFromTable Me.cboSteel, "tSteels", 1 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 17 · 20 | SelIf Me.cboTyp, CStr(ws.Cells(r, col("ТипФ")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 18 · 21 | If Me.cboTyp.ListIndex &lt; 0 Then Me.cboTyp.ListIndex = 0 | Техническое состояние формы |
| ShowFor | 19 · 22 | execStr = CStr(ws.Cells(r, col("Исполн")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 21 · 24 | SelIf Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 23 · 26 | SelIf Me.cboDN, NumTxt0(ws.Cells(r, col("DN")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 25 · 28 | SelIf Me.cboPN, NumTxt0(ws.Cells(r, col("PN")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 31 · 34 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 40 · 43 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 43 · 46 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillPN | 65 · 68 | If Me.cboDN.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 99–100 · 102 | If Me.cboTyp.ListIndex &lt; 0 Or Me.cboDN.ListIndex &lt; 0 Or Me.cboPN.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 101 · 104 | Me.lblPreview.Caption = "— выберите параметры —" | Техническое состояние формы |
| btnOK_Click | 109–110 · 112 | If Me.cboTyp.ListIndex &lt; 0 Or Me.cboDN.ListIndex &lt; 0 Or Me.cboPN.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 111 · 114 | MsgBox "Выберите тип, DN, PN и сталь.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### frmBoss

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | FillFromTable Me.cboSteel, "tSteels", 1 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 14 · 17 | If Me.cboExec.ListCount &gt; 0 Then Me.cboExec.ListIndex = 0 | Техническое состояние формы |
| ShowFor | 15 · 18 | If Me.cboSteel.ListCount &gt; 0 Then Me.cboSteel.ListIndex = 0 | Техническое состояние формы |
| ShowFor | 17 · 20 | SelectBossValue Me.cboExec, CStr(ws.Cells(r, col("Исполн")).Value2) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 18 · 21 | SelectBossValue Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).Value2) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 19 · 22 | LoadBossThreads CStr(ws.Cells(r, col("ПарамАрм")).Value2) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 20 · 23 | LoadBossLengths CStr(ws.Cells(r, col("Длина")).Value2) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 22 · 25 | LoadBossThreads "" | Восстановление, проверка или отображение состояния формы |
| ShowFor | 23 · 26 | LoadBossLengths "" | Восстановление, проверка или отображение состояния формы |
| SelectBossValue | 32 · 35 | For i = 0 To bossCombo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelectBossValue | 33 · 36 | If StrComp(CStr(bossCombo.List(i)), bossValue, vbTextCompare) = 0 Then | Восстановление, проверка или отображение состояния формы |
| LoadBossThreads | 46 · 49 | If Me.cboThread.ListCount &gt; 0 Then Me.cboThread.ListIndex = 0 | Техническое состояние формы |
| LoadBossLengths | 52 · 55 | If Me.cboLength.ListCount &gt; 0 Then Me.cboLength.ListIndex = 0 | Техническое состояние формы |
| UpdateBossPreview | 82–83 · 85 | Me.btnSave.Enabled = Me.cboExec.ListIndex &gt;= 0 And Me.cboThread.ListIndex &gt;= 0 And Me.cboLength.ListIndex &gt;= 0 And Me.cboSteel.ListIndex &gt;= 0 | Восстановление, проверка или отображение состояния формы |
| UpdateBossPreview | 88 · 91 | Me.lblPreview.Caption = "" | Техническое состояние формы |
| btnSave_Click | 97 · 100 | MsgBox "Выбранное исполнение отсутствует в базе бобышек.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### frmCap

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | FillFromTable Me.cboSteel, "tSteels", 1 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 15 · 18 | SelIf Me.cboD, NumTxt0(ws.Cells(r, col("D")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 17 · 20 | SelIf Me.cboT, NumTxt0(ws.Cells(r, col("S")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 18 · 21 | SelIf Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 19 · 22 | If Len(Trim$(CStr(ws.Cells(r, col("Тип")).value))) = 0 Then | Восстановление, проверка или отображение состояния формы |
| ShowFor | 29 · 32 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 38 · 41 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 41 · 44 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillT | 49 · 52 | If Me.cboD.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 75 · 78 | If Me.cboD.ListIndex &lt; 0 Or Me.cboT.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 76 · 79 | Me.lblPreview.Caption = "— выберите параметры —" | Техническое состояние формы |
| btnOK_Click | 84 · 87 | If Me.cboD.ListIndex &lt; 0 Or Me.cboT.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 85 · 88 | MsgBox "Выберите D, T и сталь.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### frmElbow

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 5 · 8 | Public Sub ShowFor(ByVal targetCell As Range, Optional ByVal code As String = "ELBOW") | Значение необязательного аргумента — контракт существующих вызовов |
| ShowFor | 15 · 18 | FillFromTable Me.cboSteel, "tSteels", 1 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 17 · 20 | SelIf Me.cboD, NumTxt0(ws.Cells(r, col("D")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 19 · 22 | SelIf Me.cboS, NumTxt0(ws.Cells(r, col("S")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 21 · 24 | SelIf Me.cboAngle, NumTxt0(ws.Cells(r, col("Угол")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 22 · 25 | SelIf Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 23 · 26 | If Len(Trim$(CStr(ws.Cells(r, col("Тип")).value))) = 0 Then | Восстановление, проверка или отображение состояния формы |
| ShowFor | 33 · 36 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 42 · 45 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 45 · 48 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillS | 53 · 56 | If Me.cboD.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| ElbowAngles | 68 · 71 | angles.Add 30 | Восстановление, проверка или отображение состояния формы |
| ElbowAngles | 69 · 72 | angles.Add 45 | Восстановление, проверка или отображение состояния формы |
| ElbowAngles | 70 · 73 | angles.Add 60 | Восстановление, проверка или отображение состояния формы |
| ElbowAngles | 71 · 74 | angles.Add 90 | Восстановление, проверка или отображение состояния формы |
| Preview | 102–103 · 105 | If Me.cboD.ListIndex &lt; 0 Or Me.cboS.ListIndex &lt; 0 Or Me.cboAngle.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 104 · 107 | Me.lblPreview.Caption = "— выберите все параметры —" | Техническое состояние формы |
| btnOK_Click | 112–113 · 115 | If Me.cboD.ListIndex &lt; 0 Or Me.cboS.ListIndex &lt; 0 Or Me.cboAngle.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 114 · 117 | MsgBox "Выберите D, S, угол и марку стали.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### frmExportPick

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| btnAll_Click | 4 · 7 | For i = 0 To lbPick.ListCount - 1: lbPick.selected(i) = True: Next i | Восстановление, проверка или отображение состояния формы |
| btnNone_Click | 8 · 11 | For i = 0 To lbPick.ListCount - 1: lbPick.selected(i) = False: Next i | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 11 · 14 | Me.tag = "OK": Me.Hide | Восстановление, проверка или отображение состояния формы |
| btnCancel_Click | 14 · 17 | Me.tag = "": Me.Hide | Восстановление, проверка или отображение состояния формы |
| UserForm_QueryClose | 17 · 20 | If CloseMode = 0 Then Cancel = 1: Me.tag = "": Me.Hide | Восстановление, проверка или отображение состояния формы |

### frmExportResult

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ConfirmInput | 10 · 13 | Me.Caption = "Проверка исходных данных" | Техническое состояние формы |
| ConfirmInput | 12 · 15 | Me.txtReport.Height = Me.txtReport.Height - 28 | Восстановление, проверка или отображение состояния формы |
| ConfirmInput | 13 · 16 | Set promptLabel = Me.Controls.Add("Forms.Label.1") | Восстановление, проверка или отображение состояния формы |
| ConfirmInput | 14 · 17 | promptLabel.Caption = "Продолжить формирование документа?" | Техническое состояние формы |
| ConfirmInput | 15 · 18 | promptLabel.Move 12, 334, 300, 20 | Восстановление, проверка или отображение состояния формы |
| ConfirmInput | 17 · 20 | Me.btnClose.Caption = "Нет" | Техническое состояние формы |
| ConfirmInput | 18 · 21 | Me.btnClose.Move 525, 365, 75, 25 | Восстановление, проверка или отображение состояния формы |
| ConfirmInput | 20 · 23 | Me.btnCopy.Caption = "Копировать список" | Техническое состояние формы |
| ConfirmInput | 21 · 24 | Me.btnCopy.Move 305, 365, 125, 25 | Восстановление, проверка или отображение состояния формы |
| btnCopy_Click | 56 · 59 | Me.txtReport.SelStart = 0 | Восстановление, проверка или отображение состояния формы |

### frmFlange

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 13 · 16 | FillFromTable Me.cboSteel, "tSteels", 1 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 25 · 28 | SelIf Me.cboDN, NumTxt0(ws.Cells(r, col("DN")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 27 · 30 | SelIf Me.cboPN, NumTxt0(ws.Cells(r, col("PN")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 29 · 32 | savedTyp = CStr(ws.Cells(r, col("ТипФ")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 32 · 35 | SelIf Me.cboUpl, CStr(ws.Cells(r, col("УплПов")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 33 · 36 | SelIf Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 34 · 37 | SelIf Me.cboGrK, CStr(ws.Cells(r, col("ГрК")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 40 · 43 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 49 · 52 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 52 · 55 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| CurTyp | 56 · 59 | If Me.opt11.value Then CurTyp = "11" Else CurTyp = "01" | Восстановление, проверка или отображение состояния формы |
| RefillPN | 64 · 67 | If Me.cboDN.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 112–114 · 115 | If Me.cboDN.ListIndex &lt; 0 Or Me.cboPN.ListIndex &lt; 0 Or Me.cboUpl.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Or Me.cboGrK.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 115 · 118 | Me.lblPreview.Caption = "— выберите параметры —" | Техническое состояние формы |
| btnOK_Click | 124–126 · 127 | If Me.cboDN.ListIndex &lt; 0 Or Me.cboPN.ListIndex &lt; 0 Or Me.cboUpl.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Or Me.cboGrK.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 127 · 130 | MsgBox "Выберите DN, PN, уплотн. пов., сталь и группу контроля.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### frmNonstandard

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 11 · 14 | mEdit = (Len(currentCode) &gt; 0) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 14 · 17 | sourceValue = ws.Cells(r, col("Масса 1 ед")).Value2 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 19 · 22 | Me.txtName.BackColor = IIf(Me.txtName.Locked, RGB(235, 235, 235), vbWhite) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 20 · 23 | Me.txtUnit.BackColor = IIf(Me.txtUnit.Locked, RGB(235, 235, 235), vbWhite) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 21 · 24 | Me.txtMass.BackColor = IIf(Me.txtMass.Locked, RGB(235, 235, 235), vbWhite) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 23 · 26 | Me.lblMass.Caption = "Масса единицы, кг" | Техническое состояние формы |
| ShowFor | 28 · 31 | Me.cboKind.List(i, 1) = nsLabels(i) | Восстановление, проверка или отображение состояния формы |
| btnSave_Click | 36–37 · 39 | If Me.cboKind.ListIndex &lt; 0 Or ((Not mEdit Or mSend) And (Len(Trim$(Me.txtName.value)) = 0 Or Len(Trim$(Me.txtUnit.value)) = 0)) Then | Восстановление, проверка или отображение состояния формы |
| btnSave_Click | 38 · 41 | MsgBox "Заполните наименование, единицу измерения и тип.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnSave_Click | 42 · 45 | If (Not mEdit Or mSend) And (Not ok Or m &lt;= 0) Then | Восстановление, проверка или отображение состояния формы |
| btnSave_Click | 43 · 46 | MsgBox "Укажите положительную массу единицы.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnSave_Click | 46 · 49 | selectedCode = Me.cboKind.List(Me.cboKind.ListIndex, 1) | Восстановление, проверка или отображение состояния формы |

### frmPipe

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 5 · 8 | Public Sub ShowFor(ByVal targetCell As Range, Optional ByVal code As String = "PIPE_SMLS") | Значение необязательного аргумента — контракт существующих вызовов |
| ShowFor | 16 · 19 | FillFromTable Me.cboSteel, "tSteels", 1 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 19 · 22 | SelIf Me.cboD, NumTxt0(ws.Cells(r, col("D")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 21 · 24 | Me.cboS.Enabled = (Me.cboD.ListIndex &gt;= 0) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 22 · 25 | SelIf Me.cboS, NumTxt0(ws.Cells(r, col("S")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 23 · 26 | SelIf Me.cboGroup, CStr(ws.Cells(r, col("Группа")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 24 · 27 | SelIf Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 30 · 33 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillGroups | 38 · 41 | Case Else: allowed = "&#124;А&#124;Б&#124;В&#124;Г&#124;Д&#124;" | Восстановление, проверка или отображение состояния формы |
| RefillGroups | 41 · 44 | For r = 1 To SprRows("tGroups") | Восстановление, проверка или отображение состояния формы |
| RefillGroups | 43 · 46 | If Len(g) &gt; 0 Then | Восстановление, проверка или отображение состояния формы |
| SelIf | 55 · 58 | If Len(v) = 0 Then cbo.ListIndex = -1: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 56 · 59 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 59 · 62 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillS | 67 · 70 | If Me.cboD.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| cboD_Change | 79 · 82 | Me.cboS.Enabled = (Me.cboD.ListIndex &gt;= 0) | Восстановление, проверка или отображение состояния формы |
| Preview | 99–100 · 102 | If Me.cboD.ListIndex &lt; 0 Or Me.cboS.ListIndex &lt; 0 Or Me.cboGroup.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 101 · 104 | Me.lblPreview.Caption = "— выберите все параметры —" | Техническое состояние формы |
| btnOK_Click | 109–110 · 112 | If Me.cboD.ListIndex &lt; 0 Or Me.cboS.ListIndex &lt; 0 Or Me.cboGroup.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 111 · 114 | MsgBox "Выберите D, s, группу и марку стали.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### frmPipeAllowance

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| HighlightPreset | 45 · 48 | button.BackColor = RGB(209, 229, 248) | Восстановление, проверка или отображение состояния формы |
| HighlightPreset | 47 · 50 | button.BackColor = &H8000000F | Восстановление, проверка или отображение состояния формы |
| TryReadPercent | 55 · 58 | value = 0 | Восстановление, проверка или отображение состояния формы |
| TryReadPercent | 56 · 59 | If Len(inputText) = 0 Then | Восстановление, проверка или отображение состояния формы |
| TryReadPercent | 61 · 64 | decimalMark = Mid$(CStr(0.5), 2, 1) | Восстановление, проверка или отображение состояния формы |
| TryReadPercent | 62 · 65 | inputText = Replace(Replace(inputText, ",", "."), ".", decimalMark) | Восстановление, проверка или отображение состояния формы |
| TryReadPercent | 66 · 69 | TryReadPercent = (value &gt;= 0) | Восстановление, проверка или отображение состояния формы |
| btnContinue_Click | 72 · 75 | MsgBox "Введите неотрицательное число.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| UserForm_QueryClose | 86 · 89 | If CloseMode = 0 Then | Восстановление, проверка или отображение состояния формы |

### frmSection

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| DemolitionFields | 17–19 · 20 | DemolitionFields = Array("txtMark", "txtProduct", "txtStart", "txtEnd", "txtTw", "txtTd", "txtPw", "txtPd", "cboTestMed", "cboTightMed", "cboState", "cboClassG", "cboGroupTR", "lblP1", "lblP2", "lblP3", "lblCatG", "lblCatTR") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ApplyDemolitionMode | 28 · 31 | .BackColor = IIf(disabled, RGB(235, 204, 204), mFieldColors(CStr(nm))) | Восстановление, проверка или отображение состояния формы |
| UpdateHeightCaption | 39 · 42 | If mSec &gt; 0 And Me.cboHeight.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| UpdateHeightCaption | 40 · 43 | savedHeight = CStr(ShSv().Cells(mSec + 3, 8).Value2) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 59 · 62 | If s = 0 Then Err.Raise vbObjectError + 60, , "Ячейка не относится к описанию участка." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ShowFor | 72 · 75 | SelIf Me.cboTestMed, TestMedFromCell(ws.Cells(s + 2, 5).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 74 · 77 | SelIf Me.cboTightMed, TightFromCell(ws.Cells(s + 2, 7).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 76 · 79 | SelIf Me.cboState, CStr(ws.Cells(s, 9).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 79 · 82 | SelIf Me.cboClassG, CStr(ws.Cells(s + 1, 28).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 81 · 84 | SelIf Me.cboGroupTR, CStr(ws.Cells(s + 2, 28).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 83 · 86 | SelIf Me.cboIns, CStr(ws.Cells(s + 3, 2).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 85 · 88 | SelIf Me.cboHeight, CStr(ws.Cells(s + 3, 8).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 89 · 92 | If Left$(CStr(nm), 3) &lt;&gt; "lbl" Then mSavedTechnical.Add Me.Controls(CStr(nm)).value, CStr(nm) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ShowFor | 98 · 101 | MsgBox "Не удалось открыть форму участка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FillCombo | 104 · 107 | arr = Split(items, ",") | Восстановление, проверка или отображение состояния формы |
| SelIf | 112 · 115 | If Len(v) = 0 Then cbo.ListIndex = -1: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 113 · 116 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 116 · 119 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| NumStr | 120 · 123 | If IsNumeric(v) And Not IsEmpty(v) Then NumStr = CStr(CDbl(v)) Else NumStr = "" | Восстановление, проверка или отображение состояния формы |
| TightFromCell | 124 · 127 | If Trim$(CStr(v)) = "пневм." Then TightFromCell = "пневм." Else TightFromCell = "(не проводить)" | Восстановление, проверка или отображение состояния формы |
| TestMedFromCell | 130 · 133 | If t = "гидр." Or t = "пневм." Then TestMedFromCell = t Else TestMedFromCell = "(не проводить)" | Восстановление, проверка или отображение состояния формы |
| PutSectionText | 134 · 137 | fieldCell.NumberFormat = "@" | Восстановление, проверка или отображение состояния формы |
| PutSectionText | 135 · 138 | If Len(fieldText) = 0 Then | Восстановление, проверка или отображение состояния формы |
| PutNum | 143 · 146 | If Len(Trim$(txt)) = 0 Or Not IsNumeric(Trim$(txt)) Then | Восстановление, проверка или отображение состояния формы |
| HintToEmpty | 157 · 160 | HintToEmpty = "" | Восстановление, проверка или отображение состояния формы |
| ApplyVacuumLabels | 166 · 169 | vac = (Me.cboState.ListIndex &gt;= 0 And Me.cboState.value = "вакуум") | Техническое состояние формы |
| ApplyVacuumLabels | 167 · 170 | Me.lblPw.Caption = IIf(vac, "Рабочее разрежение, МПа:", "Рабочее давление, МПа:") | Техническое состояние формы |
| ApplyVacuumLabels | 168 · 171 | Me.lblPd.Caption = IIf(vac, "Расчётное разрежение, МПа:", "Расчётное давление, МПа:") | Техническое состояние формы |
| UpdatePLabels | 173 · 176 | Me.lblP1.Caption = "": Me.lblP2.Caption = "": Me.lblP3.Caption = "" | Техническое состояние формы |
| UpdatePLabels | 177 · 180 | medOk = (Me.cboTestMed.ListIndex &gt;= 0 And Me.cboTestMed.value &lt;&gt; "(не проводить)") | Восстановление, проверка или отображение состояния формы |
| UpdatePLabels | 181 · 184 | Me.lblP1.Caption = Format(VAC_STRENGTH_DENSITY, "0.00") | Техническое состояние формы |
| UpdatePLabels | 184 · 187 | If tightOk Then Me.lblP3.Caption = Format(VAC_TIGHTNESS, "0.00") | Техническое состояние формы |
| UpdatePLabels | 186 · 189 | If Len(pw) &gt; 0 And IsNumeric(pw) Then | Восстановление, проверка или отображение состояния формы |
| UpdatePLabels | 187 · 190 | If medOk Then Me.lblP2.Caption = Format(PreviewTestPressure(CDbl(pw)), "0.00") | Техническое состояние формы |
| UpdatePLabels | 188 · 191 | If tightOk Then Me.lblP3.Caption = Format(PreviewTestPressure(CDbl(pw)), "0.00") | Техническое состояние формы |
| PreviewTestPressure | 195 · 198 | PreviewTestPressure = .RoundUp(.Round(pressureValue, 12), 2) | Восстановление, проверка или отображение состояния формы |
| UpdateCatLabels | 204 · 207 | Me.lblCatG.Caption = "": Me.lblCatTR.Caption = "" | Техническое состояние формы |
| UpdateCatLabels | 207 · 210 | klass = "": grp = "" | Восстановление, проверка или отображение состояния формы |
| UpdateCatLabels | 208 · 211 | If Me.cboClassG.ListIndex &gt;= 0 Then klass = Me.cboClassG.value | Восстановление, проверка или отображение состояния формы |
| UpdateCatLabels | 209 · 212 | If Me.cboGroupTR.ListIndex &gt;= 0 Then grp = Me.cboGroupTR.value | Восстановление, проверка или отображение состояния формы |
| UpdateCatLabels | 210 · 213 | vac = (Me.cboState.ListIndex &gt;= 0 And Me.cboState.value = "вакуум") | Техническое состояние формы |
| UpdateCatLabels | 211 · 214 | hasP = Len(Trim$(Me.txtPd.value)) &gt; 0 And IsNumeric(Trim$(Me.txtPd.value)) | Восстановление, проверка или отображение состояния формы |
| UpdateCatLabels | 212 · 215 | hasT = Len(Trim$(Me.txtTd.value)) &gt; 0 And IsNumeric(Trim$(Me.txtTd.value)) | Восстановление, проверка или отображение состояния формы |
| UpdateCatLabels | 216 · 219 | If Len(klass) = 0 Then | Восстановление, проверка или отображение состояния формы |
| UpdateCatLabels | 217 · 220 | Me.lblCatG.Caption = "" | Техническое состояние формы |
| UpdateCatLabels | 220 · 223 | Me.lblCatG.Caption = IIf(Len(cat) &gt; 0, cat, "не расч.") | Техническое состояние формы |
| UpdateCatLabels | 222 · 225 | Me.lblCatG.Caption = "не расч." | Техническое состояние формы |
| UpdateCatLabels | 225 · 228 | If Len(grp) = 0 Then | Восстановление, проверка или отображение состояния формы |
| UpdateCatLabels | 226 · 229 | Me.lblCatTR.Caption = "" | Техническое состояние формы |
| UpdateCatLabels | 228 · 231 | Me.lblCatTR.Caption = "не кат." | Техническое состояние формы |
| UpdateCatLabels | 232 · 235 | If Len(st) &gt; 0 And hasP And diam &gt; 0 Then | Восстановление, проверка или отображение состояния формы |
| UpdateCatLabels | 234 · 237 | Me.lblCatTR.Caption = IIf(Len(cat) &gt; 0, cat, "не расч.") | Техническое состояние формы |
| UpdateCatLabels | 236 · 239 | Me.lblCatTR.Caption = "не расч." | Техническое состояние формы |
| TechnicalFieldsChanged | 277 · 280 | If Left$(CStr(nm), 3) &lt;&gt; "lbl" Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 299 · 302 | If Me.cboIns.ListIndex &gt;= 0 Then ws.Cells(s + 3, 2).value = Me.cboIns.value Else ClearCell ws.Cells(s + 3, 2) | Техническое состояние формы |
| btnOK_Click | 300 · 303 | If Me.cboHeight.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 301 · 304 | If CStr(ws.Cells(s + 3, 8).value) &lt;&gt; Me.cboHeight.value Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 308 · 311 | PutSectionText ws.Cells(s, 1), CStr(Me.txtMark.value) | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 309 · 312 | PutSectionText ws.Cells(s, 2), CStr(Me.txtProduct.value) | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 310 · 313 | PutSectionText ws.Cells(s + 1, 2), CStr(Me.txtStart.value) | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 311 · 314 | PutSectionText ws.Cells(s + 2, 2), CStr(Me.txtEnd.value) | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 312 · 315 | PutNum ws.Cells(s, 4), Me.txtTw.value | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 313 · 316 | PutNum ws.Cells(s + 1, 4), Me.txtTd.value | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 314 · 317 | PutNum ws.Cells(s + 2, 4), Me.txtPw.value | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 315 · 318 | PutNum ws.Cells(s + 3, 4), Me.txtPd.value | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 316 · 319 | If Me.cboTestMed.ListIndex &gt;= 0 And Me.cboTestMed.value &lt;&gt; "(не проводить)" Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 319 · 322 | ClearCell ws.Cells(s + 2, 5) | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 322 · 325 | If Me.cboState.ListIndex &gt;= 0 Then ws.Cells(s, 9).value = Me.cboState.value Else ClearCell ws.Cells(s, 9) | Техническое состояние формы |
| btnOK_Click | 323 · 326 | cl = "": gr = "" | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 324 · 327 | If Me.cboClassG.ListIndex &gt;= 0 Then cl = Me.cboClassG.value | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 325 · 328 | If Me.cboGroupTR.ListIndex &gt;= 0 Then gr = Me.cboGroupTR.value | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 333 · 336 | modLayoutHighlight.ПодсветитьДублиУчастка s + 4, True | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 337 · 340 | If Err.Number &lt;&gt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 338 · 341 | MsgBox "Ошибка записи участка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### frmSettings

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| BrowseSettingsFolder | 36 · 39 | Set picker = Application.FileDialog(4) | Восстановление, проверка или отображение состояния формы |
| BrowseSettingsFolder | 38 · 41 | .Title = "Выберите папку" | Восстановление, проверка или отображение состояния формы |
| BrowseSettingsFolder | 40 · 43 | If Len(Trim$(CStr(pathField.value))) &gt; 0 Then | Восстановление, проверка или отображение состояния формы |
| BrowseSettingsFolder | 41 · 44 | currentFolder = ResolveProjectFolder(CStr(pathField.value), "") | Восстановление, проверка или отображение состояния формы |
| BrowseSettingsFolder | 42 · 45 | If SettingsFolderAvailable(currentFolder) Then .InitialFileName = currentFolder & "\" | Восстановление, проверка или отображение состояния формы |
| BrowseSettingsFolder | 44 · 47 | .InitialFileName = ThisWorkbook.path & "\" | Восстановление, проверка или отображение состояния формы |
| btnSave_Click | 56 · 59 | For i = 0 To 2 | Восстановление, проверка или отображение состояния формы |
| btnSave_Click | 57 · 60 | If Len(pathList(i)) &gt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnSave_Click | 59 · 62 | missing = missing & vbCrLf & labels(i) & " — " & ResolveProjectFolder(CStr(pathList(i)), "") | Восстановление, проверка или отображение состояния формы |
| btnSave_Click | 63 · 66 | If Len(missing) &gt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnSave_Click | 64–65 · 67 | If MsgBox("Сейчас недоступны следующие папки:" & missing & vbCrLf & vbCrLf & "Сохранить указанные пути?", vbYesNo + vbExclamation + vbDefaultButton2) &lt;&gt; vbYes Then Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnSave_Click | 67 · 70 | StoreProjectFolders CStr(pathList(0)), CStr(pathList(1)), CStr(pathList(2)) | Восстановление, проверка или отображение состояния формы |
| btnSave_Click | 73 · 76 | MsgBox "Не удалось сохранить настройки: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefreshSettingsPreview | 133 · 136 | documentCaption = IIf(mPreviewVt, "Ведомость трубопроводов", "Сводная спецификация") | Восстановление, проверка или отображение состояния формы |
| RefreshSettingsPreview | 134 · 137 | Me.lblPreviewMode.Caption = documentCaption & " · " & IIf(compactNames, "Компактный формат", "Развёрнутый формат") | Техническое состояние формы |
| SetSettingsSegment | 149 · 152 | segment.BackColor = IIf(activeSegment, RGB(214, 230, 245), RGB(245, 246, 248)) | Восстановление, проверка или отображение состояния формы |
| SetSettingsSegment | 150 · 153 | segment.ForeColor = IIf(activeSegment, RGB(32, 63, 91), RGB(65, 73, 82)) | Восстановление, проверка или отображение состояния формы |
| btnReleaseSignatures_Click | 156 · 159 | Me.btnReleaseSignatures.Caption = IIf(Me.btnReleaseSignatures.value, "С подписями", "Без подписей") | Техническое состояние формы |

### frmSpecFormat

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| PickFormat | 5 · 8 | Public Function PickFormat(Optional ByVal documentTitle As String = "Формирование сводной спецификации") As Long | Значение необязательного аргумента — контракт существующих вызовов |
| PickFormat | 7 · 10 | mSelection = 0 | Восстановление, проверка или отображение состояния формы |
| btnExpanded_Click | 13 · 16 | mSelection = 1 | Восстановление, проверка или отображение состояния формы |
| btnCompact_Click | 18 · 21 | mSelection = 2 | Восстановление, проверка или отображение состояния формы |

### frmSupportHB

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 11 · 14 | Me.Caption = "Опора типа ХБ" | Техническое состояние формы |
| ShowFor | 17 · 20 | SelIf Me.cboD, NumTxt0(ws.Cells(r, col("D")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 18 · 21 | SelIf Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 22 · 25 | SelIf Me.cboExec, CStr(ws.Cells(r, col("Исполн")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 23 · 26 | If Me.cboExec.ListIndex &lt; 0 And Me.cboExec.ListCount &gt; 0 Then Me.cboExec.ListIndex = 0 | Техническое состояние формы |
| ShowFor | 29 · 32 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 38 · 41 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 41 · 44 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillExec | 49 · 52 | If Me.cboD.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| RefillExec | 58 · 61 | Me.cboExec.Enabled = (Me.cboD.ListIndex &gt;= 0) | Восстановление, проверка или отображение состояния формы |
| Preview | 75 · 78 | If Me.cboD.ListIndex &lt; 0 Or Me.cboExec.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 76 · 79 | Me.lblPreview.Caption = "— выберите параметры —" | Техническое состояние формы |
| Preview | 79 · 82 | Me.lblPreview.Caption = SupportDes("SUP_HB", CDbl(Me.cboD.value), Me.cboExec.value, Me.cboSteel.value, False) | Техническое состояние формы |
| btnOK_Click | 83 · 86 | If Me.cboD.ListIndex &lt; 0 Or Me.cboExec.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 84 · 87 | MsgBox "Выберите D, исполнение и сталь.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 87–88 · 90 | WriteSupport mTarget, "SUP_HB", CDbl(Me.cboD.value), Me.cboExec.value, Me.cboSteel.value, False, False, False, False | Восстановление, проверка или отображение состояния формы |

### frmSupportKH

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 11 · 14 | Me.Caption = "Опора типа КХ" | Техническое состояние формы |
| ShowFor | 17 · 20 | SelIf Me.cboD, NumTxt0(ws.Cells(r, col("D")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 18 · 21 | SelIf Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 22 · 25 | dbKeyStr = CStr(ws.Cells(r, col("КлючБазы")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 23 · 26 | execStr = CStr(ws.Cells(r, col("Исполн")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 25 · 28 | Me.chkFixed.value = (InStr(dbKeyStr, "&#124;У") &gt; 0 Or Right$(CStr(ws.Cells(r, col("КлючПозиции")).Value2), 2) = "&#124;У") | Подбор или запись каталожной позиции по договору внутреннего массива |
| ShowFor | 27 · 30 | If Me.chkWaste.value Then execStr = Left$(execStr, Len(execStr) - 1) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 29 · 32 | SelIf Me.cboExec, Replace(execStr, "С", "") | Восстановление, проверка или отображение состояния формы |
| ShowFor | 30 · 33 | If Me.cboExec.ListIndex &lt; 0 And Me.cboExec.ListCount &gt; 0 Then Me.cboExec.ListIndex = 0 | Техническое состояние формы |
| ShowFor | 36 · 39 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 45 · 48 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 48 · 51 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillExec | 56 · 59 | If Me.cboD.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| RefillExec | 65 · 68 | Me.cboExec.Enabled = (Me.cboD.ListIndex &gt;= 0) | Восстановление, проверка или отображение состояния формы |
| Preview | 94 · 97 | If Me.cboD.ListIndex &lt; 0 Or Me.cboExec.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 95 · 98 | Me.lblPreview.Caption = "— выберите параметры —" | Техническое состояние формы |
| Preview | 100 · 103 | Me.lblPreview.Caption = SupportDes("SUP_KH", CDbl(Me.cboD.value), exec, Me.cboSteel.value, Me.chkFixed.value) | Техническое состояние формы |
| btnOK_Click | 104 · 107 | If Me.cboD.ListIndex &lt; 0 Or Me.cboExec.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 105 · 108 | MsgBox "Выберите D, исполнение и сталь.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 108–109 · 111 | WriteSupport mTarget, "SUP_KH", CDbl(Me.cboD.value), Me.cboExec.value, Me.cboSteel.value, Me.chkWelded.value, False, Me.chkWaste.value, Me.chkFixed.value | Восстановление, проверка или отображение состояния формы |

### frmSupportKP

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 11 · 14 | Me.Caption = "Опора типа КП" | Техническое состояние формы |
| ShowFor | 17 · 20 | SelIf Me.cboD, NumTxt0(ws.Cells(r, col("D")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 18 · 21 | SelIf Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 22 · 25 | execStr = CStr(ws.Cells(r, col("Исполн")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 25 · 28 | If Me.chkWaste.value Then execStr = Left$(execStr, Len(execStr) - 1) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 27 · 30 | SelIf Me.cboExec, Replace(execStr, "С", "") | Восстановление, проверка или отображение состояния формы |
| ShowFor | 28 · 31 | If Me.cboExec.ListIndex &lt; 0 And Me.cboExec.ListCount &gt; 0 Then Me.cboExec.ListIndex = 0 | Техническое состояние формы |
| ShowFor | 34 · 37 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 43 · 46 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 46 · 49 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillExec | 54 · 57 | If Me.cboD.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| RefillExec | 63 · 66 | Me.cboExec.Enabled = (Me.cboD.ListIndex &gt;= 0) | Восстановление, проверка или отображение состояния формы |
| Preview | 88 · 91 | If Me.cboD.ListIndex &lt; 0 Or Me.cboExec.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 89 · 92 | Me.lblPreview.Caption = "— выберите параметры —" | Техническое состояние формы |
| Preview | 94 · 97 | Me.lblPreview.Caption = SupportDes("SUP_KP", CDbl(Me.cboD.value), exec, Me.cboSteel.value, False) | Техническое состояние формы |
| btnOK_Click | 98 · 101 | If Me.cboD.ListIndex &lt; 0 Or Me.cboExec.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 99 · 102 | MsgBox "Выберите D, исполнение и сталь.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 102–103 · 105 | WriteSupport mTarget, "SUP_KP", CDbl(Me.cboD.value), Me.cboExec.value, Me.cboSteel.value, Me.chkWelded.value, False, Me.chkWaste.value, False | Восстановление, проверка или отображение состояния формы |

### frmSupportTO

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 11 · 14 | Me.Caption = "Опора типа ТО" | Техническое состояние формы |
| ShowFor | 20 · 23 | SelIf Me.cboD, NumTxt0(ws.Cells(r, col("D")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 21 · 24 | SelIf Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 23 · 26 | execStr = CStr(ws.Cells(r, col("Исполн")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 24 · 27 | If Len(execStr) &gt; 0 Then | Восстановление, проверка или отображение состояния формы |
| ShowFor | 25 · 28 | If Right$(execStr, 1) = "О" Then | Восстановление, проверка или отображение состояния формы |
| ShowFor | 27 · 30 | SelIf Me.cboExec, Left$(execStr, Len(execStr) - 1) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 34 · 37 | If Me.cboExec.ListCount &gt; 0 Then Me.cboExec.ListIndex = 0 | Техническое состояние формы |
| ShowFor | 41 · 44 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 50 · 53 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 53 · 56 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Preview | 73 · 76 | If Me.cboD.ListIndex &lt; 0 Or Me.cboExec.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 74 · 77 | Me.lblPreview.Caption = "— выберите параметры —" | Техническое состояние формы |
| Preview | 79 · 82 | Me.lblPreview.Caption = SupportDes("SUP_TO", CDbl(Me.cboD.value), exec, Me.cboSteel.value, False) | Техническое состояние формы |
| btnOK_Click | 83 · 86 | If Me.cboD.ListIndex &lt; 0 Or Me.cboExec.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 84 · 87 | MsgBox "Выберите D, исполнение и сталь.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 87–88 · 90 | WriteSupport mTarget, "SUP_TO", CDbl(Me.cboD.value), Me.cboExec.value, Me.cboSteel.value, False, Me.chkHole.value, False, False | Восстановление, проверка или отображение состояния формы |

### frmSupportVP

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 11 · 14 | Me.Caption = "Опора типа ВП" | Техническое состояние формы |
| ShowFor | 17 · 20 | SelIf Me.cboD, NumTxt0(ws.Cells(r, col("D")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 18 · 21 | SelIf Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 22 · 25 | execStr = CStr(ws.Cells(r, col("Исполн")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 24 · 27 | If InStr(execStr, "С") &gt; 0 Then | Восстановление, проверка или отображение состояния формы |
| ShowFor | 26 · 29 | SelIf Me.cboExec, Replace(execStr, "С", "") | Восстановление, проверка или отображение состояния формы |
| ShowFor | 31 · 34 | If Me.cboExec.ListIndex &lt; 0 And Me.cboExec.ListCount &gt; 0 Then Me.cboExec.ListIndex = 0 | Техническое состояние формы |
| ShowFor | 37 · 40 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 46 · 49 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 49 · 52 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillExec | 57 · 60 | If Me.cboD.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| RefillExec | 66 · 69 | Me.cboExec.Enabled = (Me.cboD.ListIndex &gt;= 0) | Восстановление, проверка или отображение состояния формы |
| Preview | 87 · 90 | If Me.cboD.ListIndex &lt; 0 Or Me.cboExec.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Preview | 88 · 91 | Me.lblPreview.Caption = "— выберите параметры —" | Техническое состояние формы |
| Preview | 93 · 96 | Me.lblPreview.Caption = SupportDes("SUP_VP", CDbl(Me.cboD.value), exec, Me.cboSteel.value, False) | Техническое состояние формы |
| btnOK_Click | 97 · 100 | If Me.cboD.ListIndex &lt; 0 Or Me.cboExec.ListIndex &lt; 0 Or Me.cboSteel.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 98 · 101 | MsgBox "Выберите D, исполнение и сталь.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 101–102 · 104 | WriteSupport mTarget, "SUP_VP", CDbl(Me.cboD.value), Me.cboExec.value, Me.cboSteel.value, Me.chkWelded.value, False, False, False | Восстановление, проверка или отображение состояния формы |

### frmTee

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 14 · 17 | FillFromTable Me.cboSteel, "tSteels", 1 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 15 · 18 | storedType = CStr(ws.Cells(r, col("Тип")).Value2) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 20 · 23 | SelectFittingValue Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).Value2) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 24 · 27 | If IsNumeric(saved(2)) And IsNumeric(saved(0)) Then | Восстановление, проверка или отображение состояния формы |
| ShowFor | 29 · 32 | RefreshSizes 0, saved, True | Восстановление, проверка или отображение состояния формы |
| ShowFor | 38 · 41 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefreshSizes | 51 · 54 | fittingMode = IIf(Me.optEqual.value, 1, 2) | Восстановление, проверка или отображение состояния формы |
| RefreshSizes | 62 · 65 | If i &gt;= 3 And fittingControls(i).ListCount = 1 And fittingControls(i).ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| RefreshSizes | 63 · 66 | If Not restoring Or Not IsNumeric(saved(i)) Then fittingControls(i).ListIndex = 0 | Техническое состояние формы |
| RefreshSizes | 69 · 72 | If fittingControls(i).ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| RefreshSizes | 74 · 77 | If i = 1 And Me.optEqual.value Then Exit For | Восстановление, проверка или отображение состояния формы |
| UpdateSizes | 85 · 88 | If fittingControls(i).ListIndex &gt;= 0 Then saved(i) = CDbl(fittingControls(i).value) | Восстановление, проверка или отображение состояния формы |
| cboD_Change | 95 · 98 | UpdateSizes 1 | Восстановление, проверка или отображение состояния формы |
| cboT_Change | 99 · 102 | UpdateSizes 2 | Восстановление, проверка или отображение состояния формы |
| cboD1_Change | 103 · 106 | UpdateSizes 3 | Восстановление, проверка или отображение состояния формы |
| cboT1_Change | 107 · 110 | UpdateSizes 4 | Восстановление, проверка или отображение состояния формы |
| optEqual_Click | 121 · 124 | UpdateSizes 0 | Восстановление, проверка или отображение состояния формы |
| optReducing_Click | 127 · 130 | UpdateSizes 0 | Восстановление, проверка или отображение состояния формы |
| ApplyMode | 140 · 143 | Me.Width = 400 | Восстановление, проверка или отображение состояния формы |
| ApplyMode | 141 · 144 | Me.cboSteel.Left = 196 | Восстановление, проверка или отображение состояния формы |
| ApplyMode | 142 · 145 | Me.lblGost.Left = 274: Me.lblGost.Width = 100 | Восстановление, проверка или отображение состояния формы |
| ApplyMode | 144 · 147 | Me.Width = 560 | Восстановление, проверка или отображение состояния формы |
| ApplyMode | 145 · 148 | Me.cboSteel.Left = 316 | Восстановление, проверка или отображение состояния формы |
| ApplyMode | 146 · 149 | Me.lblGost.Left = 394: Me.lblGost.Width = 140 | Восстановление, проверка или отображение состояния формы |
| ApplyMode | 148 · 151 | Me.lblPreview.Width = Me.Width - 38 | Восстановление, проверка или отображение состояния формы |
| ApplyMode | 149 · 152 | Me.btnCancel.Left = Me.Width - Me.btnCancel.Width - 28 | Восстановление, проверка или отображение состояния формы |
| ApplyMode | 150 · 153 | Me.btnOK.Left = Me.btnCancel.Left - Me.btnOK.Width - 10 | Восстановление, проверка или отображение состояния формы |
| Preview | 164 · 167 | Me.btnOK.Enabled = Me.cboD.ListIndex &gt;= 0 And Me.cboT.ListIndex &gt;= 0 And Me.cboSteel.ListIndex &gt;= 0 | Восстановление, проверка или отображение состояния формы |
| Preview | 165–166 · 168 | If Not Me.optEqual.value Then Me.btnOK.Enabled = Me.btnOK.Enabled And Me.cboD1.ListIndex &gt;= 0 And Me.cboT1.ListIndex &gt;= 0 | Восстановление, проверка или отображение состояния формы |
| Preview | 168 · 171 | Me.lblPreview.Caption = "— выберите параметры —" | Техническое состояние формы |

### frmTrans

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 18 · 21 | FillFromTable Me.cboSteel, "tSteels", 1 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 19 · 22 | storedType = CStr(ws.Cells(r, col("Тип")).Value2) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 25 · 28 | SelectFittingValue Me.cboSteel, CStr(ws.Cells(r, col("Сталь")).Value2) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 31 · 34 | SelectFittingValue Me.cboExec, IIf(CStr(ws.Cells(r, col("Исполн")).Value2) = "Э", "Э", "К") | Восстановление, проверка или отображение состояния формы |
| ShowFor | 39 · 42 | RefreshSizes 0, saved, True | Восстановление, проверка или отображение состояния формы |
| ShowFor | 50 · 53 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefreshSizes | 74 · 77 | If i &gt;= 3 And fittingControls(i).ListCount = 1 And fittingControls(i).ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| RefreshSizes | 75 · 78 | If Not restoring Or Not IsNumeric(saved(i)) Then fittingControls(i).ListIndex = 0 | Техническое состояние формы |
| RefreshSizes | 81 · 84 | If fittingControls(i).ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| UpdateSizes | 97 · 100 | If fittingControls(i).ListIndex &gt;= 0 Then saved(i) = CDbl(fittingControls(i).value) | Восстановление, проверка или отображение состояния формы |
| cboD_Change | 104 · 107 | UpdateSizes 1 | Восстановление, проверка или отображение состояния формы |
| cboT_Change | 108 · 111 | UpdateSizes 2 | Восстановление, проверка или отображение состояния формы |
| cboD1_Change | 112 · 115 | UpdateSizes 3 | Восстановление, проверка или отображение состояния формы |
| cboT1_Change | 116 · 119 | UpdateSizes 4 | Восстановление, проверка или отображение состояния формы |
| cboL_Change | 120 · 123 | UpdateSizes 5 | Восстановление, проверка или отображение состояния формы |
| Preview | 138 · 141 | Me.btnOK.Enabled = Me.cboD.ListIndex &gt;= 0 And Me.cboT.ListIndex &gt;= 0 And Me.cboSteel.ListIndex &gt;= 0 | Восстановление, проверка или отображение состояния формы |
| Preview | 140 · 143 | Me.btnOK.Enabled = Me.btnOK.Enabled And Me.cboD1.ListIndex &gt;= 0 And Me.cboT1.ListIndex &gt;= 0 And Me.cboL.ListIndex &gt;= 0 | Восстановление, проверка или отображение состояния формы |
| Preview | 142 · 145 | Me.lblPreview.Caption = "— выберите параметры и длину —" | Техническое состояние формы |
| Preview | 145–147 · 148 | Me.lblPreview.Caption = TransNameWithExec(TransDes(CDbl(Me.cboD.value), CDbl(Me.cboT.value), CDbl(Me.cboD1.value), CDbl(Me.cboT1.value), Me.cboSteel.value, Me.chkPodk.value, CDbl(Me.cboL.value), Me.cboL.ListCount &gt; 1), Me.cboExec.value) | Техническое состояние формы |

### frmTypePick

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| LstG | 6 · 9 | Set LstG = Me.Controls("lstGroups") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| LstI | 10 · 13 | Set LstI = Me.Controls("lstItems") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Init | 15 · 18 | Picked = "" | Восстановление, проверка или отображение состояния формы |
| Init | 20 · 23 | If LstG.ListIndex &lt; 0 And LstG.ListCount &gt; 0 Then LstG.ListIndex = 0 | Техническое состояние формы |
| Init | 24 · 27 | If LstI.ListIndex &lt; 0 And LstI.ListCount &gt; 0 Then LstI.ListIndex = 0 | Техническое состояние формы |
| VisibleCode | 28 · 31 | VisibleCode = (Len(c) &gt; 0) | Восстановление, проверка или отображение состояния формы |
| GroupOfRow | 34 · 37 | If Len(g) = 0 Then g = "Прочее" | Восстановление, проверка или отображение состояния формы |
| GroupOf | 44 · 47 | For r = 1 To SprRows("tTypes") | Восстановление, проверка или отображение состояния формы |
| FillGroups | 54 · 57 | Set gMin = CreateObject("Scripting.Dictionary") | Восстановление, проверка или отображение состояния формы |
| FillGroups | 55 · 58 | For r = 1 To SprRows("tTypes") | Восстановление, проверка или отображение состояния формы |
| FillGroups | 68 · 71 | If n = 0 Then Exit Sub | Восстановление, проверка или отображение состояния формы |
| FillGroups | 69 · 72 | ReDim names(1 To n): ReDim ords(1 To n) | Восстановление, проверка или отображение состояния формы |
| FillGroups | 70 · 73 | j = 0 | Восстановление, проверка или отображение состояния формы |
| FillGroups | 72 · 75 | j = j + 1: names(j) = CStr(k): ords(j) = gMin(CStr(k)) | Восстановление, проверка или отображение состояния формы |
| FillGroups | 75 · 78 | For b = a + 1 To n | Восстановление, проверка или отображение состояния формы |
| FillItems | 91 · 94 | g = "" | Восстановление, проверка или отображение состояния формы |
| FillItems | 92 · 95 | If LstG.ListIndex &gt;= 0 Then g = CStr(LstG.List(LstG.ListIndex)) | Восстановление, проверка или отображение состояния формы |
| FillItems | 93 · 96 | n = 0 | Восстановление, проверка или отображение состояния формы |
| FillItems | 94 · 97 | ReDim codes(1 To SprRows("tTypes")) | Восстановление, проверка или отображение состояния формы |
| FillItems | 95 · 98 | ReDim names(1 To SprRows("tTypes")) | Восстановление, проверка или отображение состояния формы |
| FillItems | 96 · 99 | ReDim ords(1 To SprRows("tTypes")) | Восстановление, проверка или отображение состояния формы |
| FillItems | 97 · 100 | For r = 1 To SprRows("tTypes") | Восстановление, проверка или отображение состояния формы |
| FillItems | 100 · 103 | n = n + 1 | Восстановление, проверка или отображение состояния формы |
| FillItems | 107 · 110 | For b = a + 1 To n | Восстановление, проверка или отображение состояния формы |
| FillItems | 116 · 119 | LstI.ColumnCount = 2 | Восстановление, проверка или отображение состояния формы |
| FillItems | 117 · 120 | LstI.ColumnWidths = "0 pt;320 pt" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FillItems | 120 · 123 | LstI.List(LstI.ListCount - 1, 1) = names(a) | Восстановление, проверка или отображение состояния формы |
| SelByValue | 126 · 129 | If Len(v) = 0 Then lst.ListIndex = -1: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelByValue | 127 · 130 | For i = 0 To lst.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelByValue | 130 · 133 | lst.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| lstGroups_Change | 136 · 139 | If LstI.ListCount &gt; 0 Then LstI.ListIndex = 0 | Техническое состояние формы |
| Confirm | 144 · 147 | If LstI.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| Confirm | 145 · 148 | MsgBox "Выберите элемент.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Confirm | 148 · 151 | Picked = CStr(LstI.List(LstI.ListIndex, 0)) | Восстановление, проверка или отображение состояния формы |
| btnCancel_Click | 157 · 160 | Picked = "" | Восстановление, проверка или отображение состояния формы |
| UserForm_QueryClose | 164 · 167 | Picked = "" | Восстановление, проверка или отображение состояния формы |
| InitSignatures | 175 · 178 | Picked = "" | Восстановление, проверка или отображение состояния формы |
| InitSignatures | 177 · 180 | Me.Caption = "Выбор подписи — " & surname | Техническое состояние формы |
| InitSignatures | 179 · 182 | LstI.Left = 12 | Восстановление, проверка или отображение состояния формы |
| InitSignatures | 180 · 183 | LstI.Width = Me.InsideWidth - 24 | Восстановление, проверка или отображение состояния формы |
| InitSignatures | 181 · 184 | LstI.ColumnCount = 2 | Восстановление, проверка или отображение состояния формы |
| InitSignatures | 182 · 185 | LstI.ColumnWidths = "0 pt;" & CStr(LstI.Width - 16) & " pt" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| InitSignatures | 184 · 187 | tokens = Split(Left$(CStr(leaf), InStrRev(CStr(leaf), ".") - 1), "_") | Восстановление, проверка или отображение состояния формы |
| InitSignatures | 186 · 189 | If UBound(tokens) = 2 Then labelText = tokens(0) & " — " & tokens(1) & " " & Replace(tokens(2), "-", " ") | Восстановление, проверка или отображение состояния формы |
| InitSignatures | 188 · 191 | LstI.List(LstI.ListCount - 1, 1) = labelText | Восстановление, проверка или отображение состояния формы |
| InitSignatures | 190 · 193 | LstI.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### frmValve

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 8 · 11 | Public Sub ShowFor(ByVal targetCell As Range, Optional ByVal code As String = "VALVE") | Значение необязательного аргумента — контракт существующих вызовов |
| ShowFor | 43 · 46 | FillFromTable Me.cboZPSteel, "tSteels", 1 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 44 · 47 | FillFromTable Me.cboZFSteel, "tSteels", 1 | Восстановление, проверка или отображение состояния формы |
| ShowFor | 46 · 49 | SelIf Me.cboDN, NumTxt0(ws.Cells(r, col("DN")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 48 · 51 | SelIf Me.cboPN, NumTxt0(ws.Cells(r, col("PN")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 49 · 52 | params = CStr(ws.Cells(r, col("ПарамАрм")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 50 · 53 | If Len(params) &gt; 0 Then | Восстановление, проверка или отображение состояния формы |
| ShowFor | 51 · 54 | p = Split(params, "&#124;") | Восстановление, проверка или отображение состояния формы |
| ShowFor | 52 · 55 | If UBound(p) &gt;= 17 Then | Восстановление, проверка или отображение состояния формы |
| ShowFor | 53 · 56 | SelIf Me.cboKL, p(0) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 56 · 59 | SelIf Me.cboKorp, p(3) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 57 · 60 | SelIf Me.cboKlim, p(4) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 59 · 62 | SelIf Me.cboUpl, p(6) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 61 · 64 | SelIf Me.cboZPExec, p(8) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 62 · 65 | SelIf Me.cboZPSteel, p(9) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 64 · 67 | SelIf Me.cboZFSteel, p(11) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 65 · 68 | If UBound(p) &gt;= 19 Then savedBlindSurface = p(19) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 67 · 70 | SelIf Me.cboOFTyp, p(13) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 69 · 72 | SelIf Me.cboPRTyp, p(15) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 78 · 81 | Me.Controls("txtDriveQuiz").value = CStr(ws.Cells(r, 3).Value2) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ShowFor | 91 · 94 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SetDefaults | 98 · 101 | If Me.cboKL.ListCount &gt; 0 Then Me.cboKL.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 99 · 102 | If Me.cboKorp.ListCount &gt; 0 Then Me.cboKorp.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 100 · 103 | If Me.cboKlim.ListCount &gt; 0 Then Me.cboKlim.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 101 · 104 | If Me.cboUpl.ListCount &gt; 0 Then Me.cboUpl.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 102 · 105 | If Me.cboZPExec.ListCount &gt; 0 Then Me.cboZPExec.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 103 · 106 | If Me.cboOFTyp.ListCount &gt; 0 Then Me.cboOFTyp.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 104 · 107 | If Me.cboPRTyp.ListCount &gt; 0 Then Me.cboPRTyp.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 105 · 108 | If Me.cboZPSteel.ListCount &gt; 0 Then Me.cboZPSteel.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 106 · 109 | If Me.cboZFSteel.ListCount &gt; 0 Then Me.cboZFSteel.ListIndex = 0 | Техническое состояние формы |
| SelIf | 125 · 128 | If Len(v) = 0 Then cbo.ListIndex = -1: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 126 · 129 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 127 · 130 | If cbo.List(i, cbo.BoundColumn - 1) = v Then cbo.ListIndex = i: Exit Sub | Техническое состояние формы |
| SelIf | 129 · 132 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillPN | 134 · 137 | If Me.cboPN.ListIndex &gt;= 0 Then cur = CStr(Me.cboPN.value) | Восстановление, проверка или отображение состояния формы |
| RefillPN | 137 · 140 | If Me.cboDN.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| UpdateBlindSurfaceControl | 148 · 151 | Set mBlindSurfaceLabel = Me.Controls.Add("Forms.Label.1", "lblZFSurface", False) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| UpdateBlindSurfaceControl | 150 · 153 | .Caption = "Упл. пов. заглушки" | Техническое состояние формы |
| UpdateBlindSurfaceControl | 151 · 154 | .Left = Me.cboZFSteel.Left + Me.cboZFSteel.Width + 8 | Восстановление, проверка или отображение состояния формы |
| UpdateBlindSurfaceControl | 152 · 155 | .Top = Me.cboZFSteel.Top + 3 | Восстановление, проверка или отображение состояния формы |
| UpdateBlindSurfaceControl | 153 · 156 | .Width = 108 | Восстановление, проверка или отображение состояния формы |
| UpdateBlindSurfaceControl | 154 · 157 | .Height = 16 | Восстановление, проверка или отображение состояния формы |
| UpdateBlindSurfaceControl | 156 · 159 | Set mBlindSurface = Me.Controls.Add("Forms.ComboBox.1", "cboZFSurface", False) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| UpdateBlindSurfaceControl | 160 · 163 | .Width = 52 | Восстановление, проверка или отображение состояния формы |
| UpdateBlindSurfaceControl | 162 · 165 | .style = 2 | Восстановление, проверка или отображение состояния формы |
| UpdateVisibility | 181 · 184 | hasDN = (Me.cboDN.ListIndex &gt;= 0) | Восстановление, проверка или отображение состояния формы |
| UpdateVisibility | 182 · 185 | hasPN = (Me.cboPN.ListIndex &gt;= 0) | Восстановление, проверка или отображение состояния формы |
| UpdateVisibility | 184 · 187 | dnVal = 0: pnVal = 0 | Восстановление, проверка или отображение состояния формы |
| UpdateVisibility | 187 · 190 | upl = IIf(Me.cboUpl.ListIndex &gt;= 0, Me.cboUpl.value, "B-B") | Восстановление, проверка или отображение состояния формы |
| UpdateVisibility | 192 · 195 | If dnVal &gt; 600 Then | Восстановление, проверка или отображение состояния формы |
| UpdateVisibility | 197–199 · 200 | ElseIf known And Not ( modEngine.BlindIntExists(dnVal, pnVal, "Поворотная заглушка") Or modEngine.BlindIntExists(dnVal, pnVal, "Заглушка с хвостовиком")) Then | Восстановление, проверка или отображение состояния формы |
| UpdateVisibility | 217 · 220 | UpdateBlindSurfaceControl Me.chkZF.value And upl = "E-F" | Восстановление, проверка или отображение состояния формы |
| RefillOFTyp | 233 · 236 | cur = "" | Восстановление, проверка или отображение состояния формы |
| RefillOFTyp | 234 · 237 | If Me.cboOFTyp.ListIndex &gt;= 0 Then cur = Me.cboOFTyp.value | Восстановление, проверка или отображение состояния формы |
| RefillOFTyp | 238 · 241 | If Not known Or modEngine.FlangeExists(dnVal, pnVal, "01", upl) Then | Восстановление, проверка или отображение состояния формы |
| RefillOFTyp | 243 · 246 | For i = 0 To Me.cboOFTyp.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| RefillOFTyp | 250 · 253 | If Not had Then Me.cboOFTyp.ListIndex = 0 | Техническое состояние формы |
| BuildParams | 255 · 258 | s = IIf(Me.cboKL.ListIndex &gt;= 0, Me.cboKL.value, "A") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 256 · 259 | s = s & Me.txtTFrom.value & "&#124;" & Me.txtTTo.value & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 257 · 260 | s = s & IIf(Me.cboKorp.ListIndex &gt;= 0, Me.cboKorp.value, "сталь 20") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 258 · 261 | s = s & IIf(Me.cboKlim.ListIndex &gt;= 0, Me.cboKlim.value, "У1") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 259 · 262 | s = s & Me.txtSred.value & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 260 · 263 | s = s & IIf(Me.cboUpl.ListIndex &gt;= 0, Me.cboUpl.value, "B-B") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 261 · 264 | s = s & IIf(Me.chkZP.value, "1", "0") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 262 · 265 | s = s & IIf(Me.cboZPExec.ListIndex &gt;= 0, Me.cboZPExec.value, "Поворотная заглушка") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 263 · 266 | s = s & IIf(Me.cboZPSteel.ListIndex &gt;= 0, Me.cboZPSteel.value, "20") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 264 · 267 | s = s & IIf(Me.chkZF.value, "1", "0") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 265 · 268 | s = s & IIf(Me.cboZFSteel.ListIndex &gt;= 0, Me.cboZFSteel.value, "20") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 266 · 269 | s = s & IIf(Me.chkOF.value, "1", "0") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 267 · 270 | s = s & IIf(Me.cboOFTyp.ListIndex &gt;= 0, Me.cboOFTyp.value, "11") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 268 · 271 | s = s & IIf(Me.chkPR.value, "1", "0") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 269 · 272 | s = s & IIf(Me.cboPRTyp.ListIndex &gt;= 0, Me.cboPRTyp.value, "СНП") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 270 · 273 | s = s & IIf(Me.chkSH.value, "1", "0") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 271 · 274 | s = s & IIf(Me.chkG.value, "1", "0") | Восстановление, проверка или отображение состояния формы |
| btnMassCat_Click | 375 · 378 | modValveMass.MassResetField Me, mCode, 0 | Восстановление, проверка или отображение состояния формы |
| txtBaseMass_Change | 379 · 382 | If Not mLoading Then modValveMass.MassEdited Me, mCode, 0 | Восстановление, проверка или отображение состояния формы |
| btnMassDrive_Click | 383 · 386 | modValveMass.MassResetField Me, mCode, 1 | Восстановление, проверка или отображение состояния формы |
| txtDriveMass_Change | 387 · 390 | If Not mLoading Then modValveMass.MassEdited Me, mCode, 1 | Восстановление, проверка или отображение состояния формы |
| btnMassTotal_Click | 391 · 394 | modValveMass.MassResetField Me, mCode, 2 | Восстановление, проверка или отображение состояния формы |
| txtTotalMass_Change | 395 · 398 | If Not mLoading Then modValveMass.MassEdited Me, mCode, 2 | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 402 · 405 | If Me.cboDN.ListIndex &lt; 0 Or Me.cboPN.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 403 · 406 | MsgBox "Выберите DN и PN.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 407 · 410 | quiz = CStr(Me.Controls("txtDriveQuiz").value) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 409 · 412 | If Me.cboKL.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 410 · 413 | MsgBox "Выберите класс герметичности.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 413 · 416 | If Len(Trim$(Me.txtTTo.value)) = 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 414 · 417 | MsgBox "Укажите температуру «до».", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 417 · 420 | If Me.cboKorp.ListIndex &lt; 0 Or Me.cboKlim.ListIndex &lt; 0 Or Me.cboUpl.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 418 · 421 | MsgBox "Заполните корпус, климат и уплотн. пов.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 425 · 428 | If mBlindSurface.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 426 · 429 | MsgBox "Выберите уплотнительную поверхность фланцевой заглушки из списка.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 431 · 434 | blindSurface = "B" | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 433 · 436 | If modEngine.BlindFlRow(CDbl(Me.cboDN.value), CDbl(Me.cboPN.value), blindSurface) = 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 434 · 437 | MsgBox "Для выбранных DN и PN в базе нет фланцевой заглушки с поверхностью " & blindSurface & ".", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ApplyCheckValveLayout | 467–468 · 470 | For Each controlName In Array("lblDriveMode", "cboDrive", "lblDriveQuiz", "txtDriveQuiz", "chkZP", "cboZPExec", "cboZPSteel", "chkZF", "cboZFSteel") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ApplyCheckValveLayout | 472 · 475 | If fieldControl.Top &gt;= 60 Then fieldControl.Top = fieldControl.Top - 28 | Восстановление, проверка или отображение состояния формы |
| ApplyCheckValveLayout | 474 · 477 | For Each controlName In Array("chkOF", "cboOFTyp", "chkPR", "cboPRTyp", "chkSH", "chkG") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ApplyCheckValveLayout | 475 · 478 | Me.Controls(CStr(controlName)).Top = Me.Controls(CStr(controlName)).Top - 48 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ApplyCheckValveLayout | 479 · 482 | Case "lblTotalMass", "txtTotalMass", "btnMassTotal" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ApplyCheckValveLayout | 480 · 483 | fieldControl.Top = fieldControl.Top - 106 | Восстановление, проверка или отображение состояния формы |
| ApplyCheckValveLayout | 485 · 488 | Me.fraMass.Height = 75 | Восстановление, проверка или отображение состояния формы |
| ApplyCheckValveLayout | 486 · 489 | Me.btnOK.Top = Me.chkG.Top + 28 | Восстановление, проверка или отображение состояния формы |
| ApplyCheckValveLayout | 488 · 491 | Me.Height = Me.btnOK.Top + 50 | Восстановление, проверка или отображение состояния формы |

### frmValveM

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ShowFor | 34 · 37 | SelIf Me.cboDN, NumTxt0(ws.Cells(r, col("DN")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 36 · 39 | SelIf Me.cboPN, NumTxt0(ws.Cells(r, col("PN")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 37 · 40 | params = CStr(ws.Cells(r, col("ПарамАрм")).value) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 38 · 41 | If Len(params) &gt; 0 Then | Восстановление, проверка или отображение состояния формы |
| ShowFor | 39 · 42 | p = Split(params, "&#124;") | Восстановление, проверка или отображение состояния формы |
| ShowFor | 40 · 43 | If UBound(p) &gt;= 5 Then | Восстановление, проверка или отображение состояния формы |
| ShowFor | 41 · 44 | SelIf Me.cboKL, p(0) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 44 · 47 | SelIf Me.cboKorp, p(3) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 45 · 48 | SelIf Me.cboKlim, p(4) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 47 · 50 | If UBound(p) &gt;= 8 Then | Восстановление, проверка или отображение состояния формы |
| ShowFor | 48 · 51 | SelIf Me.cboJoin, p(6) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 50 · 53 | SelIf Me.cboThreadDir, p(8) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 52 · 55 | If Me.cboJoin.ListCount &gt; 0 Then Me.cboJoin.ListIndex = 0 | Техническое состояние формы |
| ShowFor | 54 · 57 | If Me.cboThreadDir.ListCount &gt; 0 Then Me.cboThreadDir.ListIndex = 0 | Техническое состояние формы |
| ShowFor | 62 · 65 | Me.Controls("txtDriveQuiz").value = CStr(ws.Cells(r, 3).Value2) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ShowFor | 63 · 66 | UpdateValveDriveControls Me, "VALVE_M", ValveDriveFromParams("VALVE_M", params) | Восстановление, проверка или отображение состояния формы |
| ShowFor | 65 · 68 | modValveMass.MassInit Me, "VALVE_M", params | Восстановление, проверка или отображение состояния формы |
| ShowFor | 70 · 73 | MsgBox "Не удалось открыть форму: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SetDefaults | 77 · 80 | If Me.cboKL.ListCount &gt; 0 Then Me.cboKL.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 78 · 81 | If Me.cboKorp.ListCount &gt; 0 Then Me.cboKorp.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 79 · 82 | If Me.cboKlim.ListCount &gt; 0 Then Me.cboKlim.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 80 · 83 | If Me.cboJoin.ListCount &gt; 0 Then Me.cboJoin.ListIndex = 0 | Техническое состояние формы |
| SetDefaults | 81 · 84 | If Me.cboThreadDir.ListCount &gt; 0 Then Me.cboThreadDir.ListIndex = 0 | Техническое состояние формы |
| UpdateVisibility | 91 · 94 | j = "" | Восстановление, проверка или отображение состояния формы |
| UpdateVisibility | 92 · 95 | If Me.cboJoin.ListIndex &gt;= 0 Then j = Me.cboJoin.value | Восстановление, проверка или отображение состояния формы |
| UpdateVisibility | 94 · 97 | If j = "резьбовой" And Me.cboJoin.Enabled Then | Восстановление, проверка или отображение состояния формы |
| SelIf | 109 · 112 | If Len(v) = 0 Then cbo.ListIndex = -1: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelIf | 110 · 113 | For i = 0 To cbo.ListCount - 1 | Восстановление, проверка или отображение состояния формы |
| SelIf | 111 · 114 | If cbo.List(i, cbo.BoundColumn - 1) = v Then cbo.ListIndex = i: Exit Sub | Техническое состояние формы |
| SelIf | 113 · 116 | cbo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RefillPN | 118 · 121 | If Me.cboPN.ListIndex &gt;= 0 Then cur = CStr(Me.cboPN.value) | Восстановление, проверка или отображение состояния формы |
| RefillPN | 121 · 124 | If Me.cboDN.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| UpdateDriveForSize | 132 · 135 | UpdateValveDriveControls Me, "VALVE_M", ValveFormDrive(Me) | Восстановление, проверка или отображение состояния формы |
| DriveChanged | 141 · 144 | modValveMass.MassDriveChanged Me, "VALVE_M" | Восстановление, проверка или отображение состояния формы |
| cboDN_Change | 152 · 155 | modValveMass.MassSizeChanged Me, "VALVE_M" | Восстановление, проверка или отображение состояния формы |
| cboPN_Change | 159 · 162 | modValveMass.MassSizeChanged Me, "VALVE_M" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 169 · 172 | s = IIf(Me.cboKL.ListIndex &gt;= 0, Me.cboKL.value, "A") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 170 · 173 | s = s & Me.txtTFrom.value & "&#124;" & Me.txtTTo.value & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 171 · 174 | s = s & IIf(Me.cboKorp.ListIndex &gt;= 0, Me.cboKorp.value, "сталь 20") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 172 · 175 | s = s & IIf(Me.cboKlim.ListIndex &gt;= 0, Me.cboKlim.value, "У1") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 173 · 176 | s = s & Me.txtSred.value & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 174 · 177 | s = s & IIf(Me.cboJoin.ListIndex &gt;= 0, Me.cboJoin.value, "резьбовой") & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 175 · 178 | s = s & Me.txtThread.value & "&#124;" | Восстановление, проверка или отображение состояния формы |
| BuildParams | 176 · 179 | s = s & IIf(Me.cboThreadDir.ListIndex &gt;= 0, Me.cboThreadDir.value, "внутренняя") | Восстановление, проверка или отображение состояния формы |
| btnMassCat_Click | 182 · 185 | modValveMass.MassResetField Me, "VALVE_M", 0 | Восстановление, проверка или отображение состояния формы |
| btnMassDrive_Click | 190 · 193 | modValveMass.MassResetField Me, "VALVE_M", 1 | Восстановление, проверка или отображение состояния формы |
| btnMassTotal_Click | 198 · 201 | modValveMass.MassResetField Me, "VALVE_M", 2 | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 209 · 212 | If Me.cboDN.ListIndex &lt; 0 Or Me.cboPN.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 210 · 213 | MsgBox "Выберите DN и PN.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 214 · 217 | quiz = CStr(Me.Controls("txtDriveQuiz").value) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 216 · 219 | If Me.cboKL.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 217 · 220 | MsgBox "Выберите класс герметичности.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 220 · 223 | If Len(Trim$(Me.txtTTo.value)) = 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 221 · 224 | MsgBox "Укажите температуру «до».", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 224 · 227 | If Me.cboKorp.ListIndex &lt; 0 Or Me.cboKlim.ListIndex &lt; 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 225 · 228 | MsgBox "Заполните корпус и климат.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 228 · 231 | If Me.cboJoin.ListIndex &gt;= 0 Then | Восстановление, проверка или отображение состояния формы |
| btnOK_Click | 230 · 233 | MsgBox "Укажите резьбу (например М20х1,5).", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| btnOK_Click | 236 · 239 | mv = modValveMass.MassAsk(Me, "VALVE_M") | Восстановление, проверка или отображение состояния формы |

### modAKZ

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| CollectAKZAreas | 26 · 29 | missingRows = 0 | Операция реализации — см. условие и назначение процедуры |
| CollectAKZAreas | 27 · 30 | typeCol = col("Тип") | Операция реализации — см. условие и назначение процедуры |
| CollectAKZAreas | 28 · 31 | noteCol = col("Примечание") | Операция реализации — см. условие и назначение процедуры |
| CollectAKZAreas | 29 · 32 | Set casingWord = CreateObject("VBScript.RegExp") | Операция реализации — см. условие и назначение процедуры |
| CollectAKZAreas | 30 · 33 | casingWord.Pattern = "(^&#124;[^А-Яа-яЁёA-Za-z0-9_])футляр($&#124;[^А-Яа-яЁёA-Za-z0-9_])" | Операция реализации — см. условие и назначение процедуры |
| CollectAKZAreas | 32 · 35 | For s = 1 To LastUsedRow() | Операция реализации — см. условие и назначение процедуры |
| CollectAKZAreas | 34 · 37 | h = s + 4 | Операция реализации — см. условие и назначение процедуры |
| CollectAKZAreas | 37 · 40 | ins = LCase$(Trim$(CStr(ws.Cells(s + 3, 2).Value2))) | Операция реализации — см. условие и назначение процедуры |
| CollectAKZAreas | 38 · 41 | insulated = (Len(ins) &gt; 0 And InStr(ins, "без изоляции") = 0) | Операция реализации — см. условие и назначение процедуры |
| CollectAKZAreas | 39 · 42 | gas = IsGasFlow(CStr(ws.Cells(s, 2).Value2)) | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 75 · 78 | ReDim lines(1 To 22) | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 76 · 79 | lineCount = 0 | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 87 · 90 | AddAKZLine lines, lineCount, 22, aboveBare | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 88 · 91 | AddAKZLine lines, lineCount, 23, primer | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 91 · 94 | AddAKZLine lines, lineCount, 25, SolventAKZ(primer + grey + yellow) | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 93 · 96 | AddPrimedBlock lines, lineCount, 27, insulatedAbove | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 94 · 97 | AddPrimedBlock lines, lineCount, 31, bareBelow | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 95 · 98 | AddPrimedBlock lines, lineCount, 35, insulatedBelow | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 99 · 102 | AddAKZLine lines, lineCount, 39, marking | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 100 · 103 | AddAKZLine lines, lineCount, 40, enamel | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 101 · 104 | AddAKZLine lines, lineCount, 41, SolventAKZ(enamel) | Операция реализации — см. условие и назначение процедуры |
| CalculateAKZ | 104 · 107 | AddAKZLine lines, lineCount, 43, casingArea | Операция реализации — см. условие и назначение процедуры |
| AddPrimedBlock | 124 · 127 | AddAKZLine lines, lineCount, schemeLine + 1, primer | Операция реализации — см. условие и назначение процедуры |
| AddPrimedBlock | 125 · 128 | AddAKZLine lines, lineCount, schemeLine + 2, SolventAKZ(primer) | Операция реализации — см. условие и назначение процедуры |
| AddAKZLine | 131 · 134 | lineCount = lineCount + 1 | Операция реализации — см. условие и назначение процедуры |
| AddAKZLine | 133 · 136 | .Description = scheme(0) | Операция реализации — см. условие и назначение процедуры |
| AddAKZLine | 134 · 137 | .UnitLabel = scheme(1) | Операция реализации — см. условие и назначение процедуры |
| AddAKZLine | 135 · 138 | .StandardRef = scheme(2) | Операция реализации — см. условие и назначение процедуры |

### modBuilder

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| СобратьВсеФормы | 26 · 29 | MsgBox "Все формы пересобраны.", vbInformation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| GetForm | 38 · 41 | Set comp = proj.VBComponents.Add(3) | Создание и размещение штатных контролов формы |
| GetForm | 45–47 · 48 | Err.Raise vbObjectError + 50, , "Не удалось переименовать новую форму в «" & nm & "». Скорее всего, в проекте уже есть компонент с таким именем, или открыто окно дизайнера. " & "Закройте окна форм в VBE, удалите дубликат и повторите." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ClearControls | 51 · 54 | Do While comp.Designer.Controls.count &gt; 0 | Создание и размещение штатных контролов формы |
| ClearControls | 52 · 55 | comp.Designer.Controls.Remove 0 | Создание и размещение штатных контролов формы |
| AddLabel | 56–58 · 59 | Private Sub AddLabel(ByVal comp As Object, ByVal nm As String, ByVal cap As String, ByVal L As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, Optional ByVal border As Long = 0) | Значение необязательного аргумента — контракт существующих вызовов |
| AddLabel | 60 · 63 | Set c = comp.Designer.Controls.Add("Forms.Label.1") | Создание и размещение штатных контролов формы |
| AddCombo | 69 · 72 | Set c = comp.Designer.Controls.Add("Forms.ComboBox.1") | Создание и размещение штатных контролов формы |
| AddCombo | 70 · 73 | c.name = nm: c.style = 2 | Создание и размещение штатных контролов формы |
| AddCheck | 77 · 80 | Set c = comp.Designer.Controls.Add("Forms.CheckBox.1") | Создание и размещение штатных контролов формы |
| AddOption | 85 · 88 | Set c = comp.Designer.Controls.Add("Forms.OptionButton.1") | Создание и размещение штатных контролов формы |
| AddButton | 93 · 96 | Set c = comp.Designer.Controls.Add("Forms.CommandButton.1") | Создание и размещение штатных контролов формы |
| AddButtonIn | 101 · 104 | Set c = host.Controls.Add("Forms.CommandButton.1") | Создание и размещение штатных контролов формы |
| AddFrame | 109 · 112 | Set f = host.Controls.Add("Forms.Frame.1") | Создание и размещение штатных контролов формы |
| AddLabelIn | 115–117 · 118 | Private Sub AddLabelIn(ByVal host As Object, ByVal nm As String, ByVal cap As String, ByVal L As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, Optional ByVal border As Long = 0) | Значение необязательного аргумента — контракт существующих вызовов |
| AddLabelIn | 119 · 122 | Set c = host.Controls.Add("Forms.Label.1") | Создание и размещение штатных контролов формы |
| AddComboIn | 128 · 131 | Set c = host.Controls.Add("Forms.ComboBox.1") | Создание и размещение штатных контролов формы |
| AddComboIn | 129 · 132 | c.name = nm: c.style = 2 | Создание и размещение штатных контролов формы |
| AddTextIn | 136 · 139 | Set c = host.Controls.Add("Forms.TextBox.1") | Создание и размещение штатных контролов формы |
| Собрать_frmTee | 147 · 150 | Set comp = GetForm("frmTee") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 149 · 152 | comp.Properties("Caption").value = "Тройник" | Техническое состояние формы |
| Собрать_frmTee | 154 · 157 | AddOption comp, "optEqual", "равнопроходной", 24, 10, 150, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 155 · 158 | AddOption comp, "optReducing", "переходной", 180, 10, 150, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 157 · 160 | AddLabel comp, "lblPrefix", "Тройник", 10, 42, 48, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 158 · 161 | AddCombo comp, "cboD", 62, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 159 · 162 | AddLabel comp, "lblX", "х", 118, 42, 10, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 160 · 163 | AddCombo comp, "cboT", 130, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 161 · 164 | AddLabel comp, "lblDash1", "-", 186, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 162 · 165 | AddCombo comp, "cboD1", 196, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 163 · 166 | AddLabel comp, "lblX2", "х", 252, 42, 10, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 164 · 167 | AddLabel comp, "lblT1", "", 264, 38, 40, 20, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 165 · 168 | AddCombo comp, "cboT1", 264, 38, 40, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 166 · 169 | AddLabel comp, "lblDash2", "-", 306, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 167 · 170 | AddCombo comp, "cboSteel", 316, 38, 72, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 168 · 171 | AddLabel comp, "lblGost", "", 394, 42, 140, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 170 · 173 | AddCheck comp, "chkPodk", "Подконтрольная деталь (П)", 10, 66, 210, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 172 · 175 | AddLabel comp, "lblPreview", "", 10, 92, 522, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 174 · 177 | AddButton comp, "btnOK", "ОК", 352, 140, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTee | 175 · 178 | AddButton comp, "btnCancel", "Отмена", 447, 140, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 180 · 183 | Set comp = GetForm("frmSection") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 182 · 185 | comp.Properties("Caption").value = "Участок" | Техническое состояние формы |
| Собрать_frmSection | 188 · 191 | AddLabel comp, "lblMark", "Участок", 8, 8, 70, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 189 · 192 | AddTextIn comp.Designer, "txtMark", 8, 24, 70, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 192 · 195 | AddLabel comp, "lblProduct", "Наименование потока", 84, 8, 210, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 193 · 196 | AddTextIn comp.Designer, "txtProduct", 84, 24, 210, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 194 · 197 | AddLabel comp, "lblStart", "Начало", 84, 52, 210, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 195 · 198 | AddTextIn comp.Designer, "txtStart", 84, 68, 210, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 196 · 199 | AddLabel comp, "lblEnd", "Конец", 84, 96, 210, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 197 · 200 | AddTextIn comp.Designer, "txtEnd", 84, 112, 210, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 198 · 201 | AddLabel comp, "lblIns", "Изоляция", 84, 140, 210, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 199 · 202 | AddCombo comp, "cboIns", 84, 156, 210, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 202 · 205 | AddLabel comp, "lblTw", "Рабочая температура, °C:", 300, 8, 170, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 203 · 206 | AddTextIn comp.Designer, "txtTw", 300, 24, 170, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 204 · 207 | AddLabel comp, "lblTd", "Расчетная температура, °C:", 300, 52, 170, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 205 · 208 | AddTextIn comp.Designer, "txtTd", 300, 68, 170, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 206 · 209 | AddLabel comp, "lblPw", "Рабочее давление, МПа:", 300, 96, 170, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 207 · 210 | AddTextIn comp.Designer, "txtPw", 300, 112, 170, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 208 · 211 | AddLabel comp, "lblPd", "Расчетное давление, МПа:", 300, 140, 170, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 209 · 212 | AddTextIn comp.Designer, "txtPd", 300, 156, 170, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 212 · 215 | AddLabel comp, "lblTestHead", "Давление испытаний, МПа:", 476, 8, 200, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 213 · 216 | AddLabel comp, "lblH1", "прочность", 476, 52, 64, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 214 · 217 | AddLabel comp, "lblH2", "плотность", 544, 52, 64, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 215 · 218 | AddLabel comp, "lblH3", "герметичность", 612, 52, 64, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 216 · 219 | AddCombo comp, "cboTestMed", 476, 112, 132, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 217 · 220 | AddCombo comp, "cboTightMed", 612, 112, 64, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 218 · 221 | AddLabel comp, "lblP1", "", 476, 156, 64, 20, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 219 · 222 | AddLabel comp, "lblP2", "", 544, 156, 64, 20, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 220 · 223 | AddLabel comp, "lblP3", "", 612, 156, 64, 20, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 223 · 226 | AddLabel comp, "lblState", "Состояние среды:", 682, 8, 170, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 224 · 227 | AddCombo comp, "cboState", 682, 24, 170, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 225 · 228 | AddLabel comp, "lblClassG", "Класс среды:", 682, 52, 170, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 226 · 229 | AddCombo comp, "cboClassG", 682, 68, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 227 · 230 | AddLabel comp, "lblCatG", "", 768, 68, 84, 20, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 228 · 231 | AddLabel comp, "lblGroupTR", "Группа по ТР ТС:", 682, 96, 170, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 229 · 232 | AddCombo comp, "cboGroupTR", 682, 112, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 230 · 233 | AddLabel comp, "lblCatTR", "", 768, 112, 84, 20, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 231 · 234 | AddLabel comp, "lblHeight", "Отметка всего участка", 682, 140, 170, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 232 · 235 | AddCombo comp, "cboHeight", 682, 156, 170, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 235 · 238 | With comp.Designer.Controls("lblP1"): .BackStyle = 1: .BackColor = vbWhite: End With | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 236 · 239 | With comp.Designer.Controls("lblP2"): .BackStyle = 1: .BackColor = vbWhite: End With | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 237 · 240 | With comp.Designer.Controls("lblP3"): .BackStyle = 1: .BackColor = vbWhite: End With | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 238 · 241 | With comp.Designer.Controls("lblCatG"): .BackStyle = 1: .BackColor = vbWhite: End With | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 239 · 242 | With comp.Designer.Controls("lblCatTR"): .BackStyle = 1: .BackColor = vbWhite: End With | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 242 · 245 | comp.Designer.Controls("lblTestHead").TextAlign = 2 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 243 · 246 | comp.Designer.Controls("lblH1").TextAlign = 2 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 244 · 247 | comp.Designer.Controls("lblH2").TextAlign = 2 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 245 · 248 | comp.Designer.Controls("lblH3").TextAlign = 2 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 246 · 249 | comp.Designer.Controls("lblP1").TextAlign = 2 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 247 · 250 | comp.Designer.Controls("lblP2").TextAlign = 2 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 248 · 251 | comp.Designer.Controls("lblP3").TextAlign = 2 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 249 · 252 | comp.Designer.Controls("lblCatG").TextAlign = 2 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 250 · 253 | comp.Designer.Controls("lblCatTR").TextAlign = 2 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 252 · 255 | AddButton comp, "btnOK", "ОК", 676, 190, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 253 · 256 | AddButton comp, "btnCancel", "Отмена", 767, 190, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 254 · 257 | With comp.Designer.Controls.Add("Forms.CheckBox.1", "chkDemolition", True) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSection | 255 · 258 | .Caption = "Участок для демонтажа" | Техническое состояние формы |
| Собрать_frmSection | 256 · 259 | .Left = 84 | Создание и размещение штатных контролов формы |
| Собрать_frmSection | 257 · 260 | .Top = 190 | Создание и размещение штатных контролов формы |
| Собрать_frmSection | 258 · 261 | .Width = 210 | Создание и размещение штатных контролов формы |
| Собрать_frmSection | 259 · 262 | .Height = 24 | Создание и размещение штатных контролов формы |
| Собрать_frmTrans | 265 · 268 | Set comp = GetForm("frmTrans") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 267 · 270 | comp.Properties("Caption").value = "Переход" | Техническое состояние формы |
| Собрать_frmTrans | 271 · 274 | AddLabel comp, "lblExec", "Исполнение:", 10, 12, 62, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 272 · 275 | AddCombo comp, "cboExec", 76, 8, 46, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 274 · 277 | AddLabel comp, "lblPrefix", "Переход", 10, 42, 48, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 275 · 278 | AddCombo comp, "cboD", 62, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 276 · 279 | AddLabel comp, "lblX", "х", 118, 42, 10, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 277 · 280 | AddCombo comp, "cboT", 130, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 278 · 281 | AddLabel comp, "lblDash1", "-", 186, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 279 · 282 | AddCombo comp, "cboD1", 196, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 280 · 283 | AddLabel comp, "lblX2", "х", 252, 42, 10, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 281 · 284 | AddLabel comp, "lblT1", "", 264, 38, 40, 20, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 282 · 285 | AddCombo comp, "cboT1", 264, 38, 40, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 283 · 286 | AddLabel comp, "lblDash2", "-", 306, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 284 · 287 | AddCombo comp, "cboSteel", 316, 38, 72, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 285 · 288 | AddLabel comp, "lblGost", "", 394, 42, 140, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 287 · 290 | AddLabel comp, "lblL", "L, мм", 10, 66, 40, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 288 · 291 | AddLabel comp, "lblLVal", "", 52, 66, 54, 20, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 289 · 292 | AddCombo comp, "cboL", 52, 62, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 290 · 293 | AddCheck comp, "chkPodk", "Подконтрольная деталь (П)", 120, 66, 210, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 292 · 295 | AddLabel comp, "lblPreview", "", 10, 92, 522, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 294 · 297 | AddButton comp, "btnOK", "ОК", 352, 140, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTrans | 295 · 298 | AddButton comp, "btnCancel", "Отмена", 447, 140, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportPick | 304 · 307 | Set comp = GetForm("frmSupportPick") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportPick | 306 · 309 | comp.Properties("Caption").value = "Выбор типа опоры" | Техническое состояние формы |
| Собрать_frmSupportPick | 310 · 313 | AddCombo comp, "cboSupport", 10, 15, 240, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportPick | 311 · 314 | AddButton comp, "btnOK", "Выбрать", 60, 50, 70, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportPick | 312 · 315 | AddButton comp, "btnCancel", "Отмена", 140, 50, 70, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportTO | 317 · 320 | Set comp = GetForm("frmSupportTO") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportTO | 319 · 322 | comp.Properties("Caption").value = "Опора типа ТО" | Техническое состояние формы |
| Собрать_frmSupportTO | 323 · 326 | AddLabel comp, "lblD", "Диаметр", 10, 12, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportTO | 324 · 327 | AddCombo comp, "cboD", 65, 10, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportTO | 325 · 328 | AddLabel comp, "lblExec", "Исполнение", 155, 12, 60, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportTO | 326 · 329 | AddCombo comp, "cboExec", 220, 10, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportTO | 328 · 331 | AddLabel comp, "lblSteel", "Сталь", 10, 42, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportTO | 329 · 332 | AddCombo comp, "cboSteel", 65, 40, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportTO | 331 · 334 | AddCheck comp, "chkHole", "Отверстия в плите (О)", 10, 70, 150, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportTO | 333 · 336 | AddLabel comp, "lblPreview", "", 10, 100, 315, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportTO | 334 · 337 | AddButton comp, "btnOK", "ОК", 150, 170, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportTO | 335 · 338 | AddButton comp, "btnCancel", "Отмена", 240, 170, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportVP | 340 · 343 | Set comp = GetForm("frmSupportVP") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportVP | 342 · 345 | comp.Properties("Caption").value = "Опора типа ВП" | Техническое состояние формы |
| Собрать_frmSupportVP | 346 · 349 | AddLabel comp, "lblD", "Диаметр", 10, 12, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportVP | 347 · 350 | AddCombo comp, "cboD", 65, 10, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportVP | 348 · 351 | AddLabel comp, "lblExec", "Исполнение", 155, 12, 60, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportVP | 349 · 352 | AddCombo comp, "cboExec", 220, 10, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportVP | 351 · 354 | AddLabel comp, "lblSteel", "Сталь", 10, 42, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportVP | 352 · 355 | AddCombo comp, "cboSteel", 65, 40, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportVP | 354 · 357 | AddCheck comp, "chkWelded", "Сварной корпус (С)", 10, 70, 150, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportVP | 356 · 359 | AddLabel comp, "lblPreview", "", 10, 100, 315, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportVP | 357 · 360 | AddButton comp, "btnOK", "ОК", 150, 170, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportVP | 358 · 361 | AddButton comp, "btnCancel", "Отмена", 240, 170, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportHB | 363 · 366 | Set comp = GetForm("frmSupportHB") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportHB | 365 · 368 | comp.Properties("Caption").value = "Опора типа ХБ" | Техническое состояние формы |
| Собрать_frmSupportHB | 369 · 372 | AddLabel comp, "lblD", "Диаметр", 10, 12, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportHB | 370 · 373 | AddCombo comp, "cboD", 65, 10, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportHB | 371 · 374 | AddLabel comp, "lblExec", "Исполнение", 155, 12, 60, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportHB | 372 · 375 | AddCombo comp, "cboExec", 220, 10, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportHB | 374 · 377 | AddLabel comp, "lblSteel", "Сталь", 10, 42, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportHB | 375 · 378 | AddCombo comp, "cboSteel", 65, 40, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportHB | 377 · 380 | AddLabel comp, "lblPreview", "", 10, 80, 315, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportHB | 378 · 381 | AddButton comp, "btnOK", "ОК", 150, 150, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportHB | 379 · 382 | AddButton comp, "btnCancel", "Отмена", 240, 150, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 384 · 387 | Set comp = GetForm("frmSupportKP") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 386 · 389 | comp.Properties("Caption").value = "Опора типа КП" | Техническое состояние формы |
| Собрать_frmSupportKP | 390 · 393 | AddLabel comp, "lblD", "Диаметр", 10, 12, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 391 · 394 | AddCombo comp, "cboD", 65, 10, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 392 · 395 | AddLabel comp, "lblExec", "Исполнение", 155, 12, 60, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 393 · 396 | AddCombo comp, "cboExec", 220, 10, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 395 · 398 | AddLabel comp, "lblSteel", "Сталь", 10, 42, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 396 · 399 | AddCombo comp, "cboSteel", 65, 40, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 398 · 401 | AddCheck comp, "chkWelded", "Сварной корпус (С)", 10, 70, 150, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 399 · 402 | AddCheck comp, "chkWaste", "Вырез для спутника (в)", 10, 90, 130, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 401 · 404 | AddLabel comp, "lblPreview", "", 10, 120, 335, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 402 · 405 | AddButton comp, "btnOK", "ОК", 160, 210, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKP | 403 · 406 | AddButton comp, "btnCancel", "Отмена", 250, 210, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 408 · 411 | Set comp = GetForm("frmSupportKH") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 410 · 413 | comp.Properties("Caption").value = "Опора типа КХ" | Техническое состояние формы |
| Собрать_frmSupportKH | 414 · 417 | AddLabel comp, "lblD", "Диаметр", 10, 12, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 415 · 418 | AddCombo comp, "cboD", 65, 10, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 416 · 419 | AddLabel comp, "lblExec", "Исполнение", 155, 12, 60, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 417 · 420 | AddCombo comp, "cboExec", 220, 10, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 419 · 422 | AddLabel comp, "lblSteel", "Сталь", 10, 42, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 420 · 423 | AddCombo comp, "cboSteel", 65, 40, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 422 · 425 | AddCheck comp, "chkWelded", "Сварной корпус (С)", 10, 70, 150, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 423 · 426 | AddCheck comp, "chkWaste", "Вырез для спутника (в)", 10, 90, 130, 14 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 424 · 427 | AddCheck comp, "chkFixed", "Использовать как неподвижную (с упорами)", 10, 110, 250, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 426 · 429 | AddLabel comp, "lblPreview", "", 10, 140, 335, 40, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 427 · 430 | AddButton comp, "btnOK", "ОК", 160, 230, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSupportKH | 428 · 431 | AddButton comp, "btnCancel", "Отмена", 250, 230, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| СписокКомпонентов | 434–435 · 437 | msg = msg & i & ": " & ThisWorkbook.VBProject.VBComponents(i).name & "  (тип " & ThisWorkbook.VBProject.VBComponents(i).Type & ")" & vbCrLf | Создание и размещение штатных контролов формы |
| СписокКомпонентов | 437 · 440 | MsgBox msg, vbInformation, "Компоненты проекта" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 442 · 445 | Set comp = GetForm("frmFlange") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 444 · 447 | comp.Properties("Caption").value = "Фланец" | Техническое состояние формы |
| Собрать_frmFlange | 448 · 451 | AddOption comp, "opt11", "Тип 11 (приварной встык)", 24, 8, 150, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 449 · 452 | AddOption comp, "opt01", "Тип 01 (плоский)", 180, 8, 150, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 451 · 454 | AddLabel comp, "lblPrefix", "Фланец", 10, 38, 48, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 452 · 455 | AddCombo comp, "cboDN", 62, 34, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 453 · 456 | AddCombo comp, "cboPN", 120, 34, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 454 · 457 | AddLabel comp, "lblTyp", "", 178, 38, 30, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 455 · 458 | AddLabel comp, "lblRow", "1", 210, 38, 20, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 456 · 459 | AddCombo comp, "cboUpl", 234, 34, 40, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 457 · 460 | AddCombo comp, "cboSteel", 278, 34, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 458 · 461 | AddCombo comp, "cboGrK", 342, 34, 50, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 459 · 462 | AddLabel comp, "lblGost", "", 396, 38, 140, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 461 · 464 | AddLabel comp, "lblPreview", "", 10, 64, 522, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 463 · 466 | AddButton comp, "btnOK", "ОК", 352, 110, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmFlange | 464 · 467 | AddButton comp, "btnCancel", "Отмена", 447, 110, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 469 · 472 | Set comp = GetForm("frmCap") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 471 · 474 | comp.Properties("Caption").value = "Заглушка эллиптическая" | Техническое состояние формы |
| Собрать_frmCap | 474 · 477 | AddLabel comp, "lblPrefix", "Заглушка", 10, 42, 48, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 475 · 478 | AddCombo comp, "cboD", 62, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 476 · 479 | AddLabel comp, "lblX", "х", 118, 42, 10, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 477 · 480 | AddCombo comp, "cboT", 130, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 478 · 481 | AddLabel comp, "lblDash1", "-", 186, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 479 · 482 | AddCombo comp, "cboSteel", 196, 38, 72, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 480 · 483 | AddLabel comp, "lblGost", "", 274, 42, 150, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 481 · 484 | AddCheck comp, "chkPodk", "Подконтрольная деталь (П)", 10, 66, 210, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 482 · 485 | AddLabel comp, "lblPreview", "", 10, 92, 440, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 483 · 486 | AddButton comp, "btnOK", "ОК", 292, 140, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmCap | 484 · 487 | AddButton comp, "btnCancel", "Отмена", 387, 140, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 489 · 492 | Set comp = GetForm("frmBlindFl") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 491 · 494 | comp.Properties("Caption").value = "Заглушка фланцевая" | Техническое состояние формы |
| Собрать_frmBlindFl | 494 · 497 | AddLabel comp, "lblPrefix", "Заглушка", 10, 42, 48, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 495 · 498 | AddCombo comp, "cboDN", 62, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 496 · 499 | AddLabel comp, "lblDash1", "-", 118, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 497 · 500 | AddCombo comp, "cboPN", 128, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 498 · 501 | AddLabel comp, "lblDash2", "-", 184, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 499 · 502 | AddCombo comp, "cboUpl", 194, 38, 40, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 500 · 503 | AddLabel comp, "lblDash3", "-", 236, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 501 · 504 | AddLabel comp, "lblRow", "1", 246, 38, 20, 20, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 502 · 505 | AddLabel comp, "lblDash4", "-", 268, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 503 · 506 | AddCombo comp, "cboSteel", 278, 38, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 504 · 507 | AddLabel comp, "lblDash5", "-", 340, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 505 · 508 | AddCombo comp, "cboGrK", 350, 38, 50, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 506 · 509 | AddLabel comp, "lblGost", "", 404, 42, 140, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 507 · 510 | AddLabel comp, "lblPreview", "", 10, 72, 522, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 508 · 511 | AddButton comp, "btnOK", "ОК", 352, 120, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindFl | 509 · 512 | AddButton comp, "btnCancel", "Отмена", 447, 120, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 514 · 517 | Set comp = GetForm("frmBlindInt") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 516 · 519 | comp.Properties("Caption").value = "Заглушка межфланцевая" | Техническое состояние формы |
| Собрать_frmBlindInt | 519 · 522 | AddOption comp, "optTurn", "поворотная", 24, 8, 120, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 520 · 523 | AddOption comp, "optTail", "с хвостовиком", 150, 8, 140, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 521 · 524 | AddLabel comp, "lblPrefix", "Заглушка", 10, 42, 48, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 522 · 525 | AddCombo comp, "cboTyp", 62, 38, 40, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 523 · 526 | AddLabel comp, "lblDash1", "-", 104, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 524 · 527 | AddCombo comp, "cboDN", 114, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 525 · 528 | AddLabel comp, "lblDash2", "-", 170, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 526 · 529 | AddCombo comp, "cboPN", 180, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 527 · 530 | AddLabel comp, "lblDash3", "-", 236, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 528 · 531 | AddCombo comp, "cboSteel", 246, 38, 72, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 529 · 532 | AddLabel comp, "lblGost", "", 324, 42, 170, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 530 · 533 | AddLabel comp, "lblPreview", "", 10, 72, 482, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 531 · 534 | AddButton comp, "btnOK", "ОК", 322, 120, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBlindInt | 532 · 535 | AddButton comp, "btnCancel", "Отмена", 417, 120, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 537 · 540 | Set comp = GetForm("frmPipe") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 539 · 542 | comp.Properties("Caption").value = "Труба" | Техническое состояние формы |
| Собрать_frmPipe | 542 · 545 | AddLabel comp, "lblPrefix", "Труба", 10, 14, 48, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 543 · 546 | AddCombo comp, "cboD", 62, 10, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 544 · 547 | AddLabel comp, "lblX", "х", 118, 14, 10, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 545 · 548 | AddCombo comp, "cboS", 130, 10, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 546 · 549 | AddLabel comp, "lblDash1", "-", 186, 14, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 547 · 550 | AddCombo comp, "cboGroup", 196, 10, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 548 · 551 | AddCombo comp, "cboSteel", 254, 10, 72, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 549 · 552 | AddLabel comp, "lblND1", "", 10, 40, 260, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 550 · 553 | AddLabel comp, "lblND2", "", 274, 40, 260, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 551 · 554 | AddLabel comp, "lblPreview", "", 10, 66, 522, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 552 · 555 | AddButton comp, "btnOK", "ОК", 352, 112, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipe | 553 · 556 | AddButton comp, "btnCancel", "Отмена", 447, 112, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipePick | 558 · 561 | Set comp = GetForm("frmPipePick") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipePick | 560 · 563 | comp.Properties("Caption").value = "Выбор типа трубы" | Техническое состояние формы |
| Собрать_frmPipePick | 563 · 566 | AddCombo comp, "cboPipe", 10, 15, 260, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipePick | 564 · 567 | AddButton comp, "btnOK", "Выбрать", 70, 50, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmPipePick | 565 · 568 | AddButton comp, "btnCancel", "Отмена", 160, 50, 80, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| AddList | 571 · 574 | Set c = comp.Designer.Controls.Add("Forms.ListBox.1") | Создание и размещение штатных контролов формы |
| Собрать_frmTypePick | 578 · 581 | Set comp = GetForm("frmTypePick") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTypePick | 580 · 583 | comp.Properties("Caption").value = "Выбор типа элемента" | Техническое состояние формы |
| Собрать_frmTypePick | 583 · 586 | AddLabel comp, "lblGroups", "Группы:", 10, 8, 180, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTypePick | 584 · 587 | AddLabel comp, "lblItems", "Элементы группы:", 200, 8, 340, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTypePick | 585 · 588 | AddList comp, "lstGroups", 10, 26, 180, 200 | Создание и размещение штатных контролов формы |
| Собрать_frmTypePick | 586 · 589 | AddList comp, "lstItems", 200, 26, 340, 200 | Создание и размещение штатных контролов формы |
| Собрать_frmTypePick | 587 · 590 | AddButton comp, "btnOK", "ОК", 350, 236, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTypePick | 588 · 591 | AddButton comp, "btnCancel", "Отмена", 445, 236, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTypePick | 589 · 592 | comp.Designer.Controls("btnOK").Default = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmTypePick | 590 · 593 | comp.Designer.Controls("btnCancel").Cancel = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 595 · 598 | Set comp = GetForm("frmValve") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 597 · 600 | comp.Properties("Caption").value = "Кран шаровой фланцевый" | Техническое состояние формы |
| Собрать_frmValve | 601 · 604 | AddLabel comp, "lblDN", "DN", 10, 10, 30, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 602 · 605 | AddCombo comp, "cboDN", 44, 8, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 603 · 606 | AddLabel comp, "lblPN", "PN, МПа", 110, 10, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 604 · 607 | AddCombo comp, "cboPN", 164, 8, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 606 · 609 | AddLabel comp, "lblKL", "Класс герм.", 10, 38, 70, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 607 · 610 | AddCombo comp, "cboKL", 84, 36, 140, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 609 · 612 | AddLabel comp, "lblTFrom", "от", 10, 66, 20, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 610 · 613 | AddTextIn comp.Designer, "txtTFrom", 34, 64, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 611 · 614 | AddLabel comp, "lblTTo", "до", 100, 66, 20, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 612 · 615 | AddTextIn comp.Designer, "txtTTo", 124, 64, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 613 · 616 | AddLabel comp, "lblTUnit", "°С", 190, 66, 20, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 615 · 618 | AddLabel comp, "lblKorp", "Корпус", 10, 94, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 616 · 619 | AddCombo comp, "cboKorp", 64, 92, 160, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 617 · 620 | AddLabel comp, "lblKlim", "Климат", 10, 122, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 618 · 621 | AddCombo comp, "cboKlim", 64, 120, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 619 · 622 | AddLabel comp, "lblSred", "Среда", 10, 150, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 620 · 623 | AddTextIn comp.Designer, "txtSred", 64, 148, 160, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 621 · 624 | AddLabel comp, "lblUpl", "Упл. пов.", 10, 178, 60, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 622 · 625 | AddCombo comp, "cboUpl", 74, 176, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 624 · 627 | AddLabel comp, "lblKompl", "В комплекте с:", 10, 206, 200, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 625 · 628 | AddCheck comp, "chkZP", "Межфланцевая заглушка", 10, 228, 200, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 626 · 629 | AddCombo comp, "cboZPExec", 220, 226, 140, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 627 · 630 | AddCombo comp, "cboZPSteel", 370, 226, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 628 · 631 | AddCheck comp, "chkZF", "Фланцевая заглушка", 10, 252, 200, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 629 · 632 | AddCombo comp, "cboZFSteel", 220, 250, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 630 · 633 | AddCheck comp, "chkOF", "Ответные фланцы", 10, 276, 200, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 631 · 634 | AddCombo comp, "cboOFTyp", 220, 274, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 632 · 635 | AddCheck comp, "chkPR", "Прокладки", 10, 300, 200, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 633 · 636 | AddCombo comp, "cboPRTyp", 220, 298, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 634 · 637 | AddCheck comp, "chkSH", "Шпильки", 10, 324, 200, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 635 · 638 | AddCheck comp, "chkG", "Гайки", 10, 348, 200, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 638 · 641 | Set f = AddFrame(comp.Designer, "fraMass", "Масса", 248, 6, 262, 100) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 641 · 644 | AddButton comp, "btnOK", "ОК", 322, 390, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValve | 642 · 645 | AddButton comp, "btnCancel", "Отмена", 417, 390, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 648 · 651 | Set comp = GetForm("frmValveM") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 650 · 653 | comp.Properties("Caption").value = "Кран шаровой муфтовый" | Техническое состояние формы |
| Собрать_frmValveM | 654 · 657 | AddLabel comp, "lblDN", "DN", 10, 10, 30, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 655 · 658 | AddCombo comp, "cboDN", 44, 8, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 656 · 659 | AddLabel comp, "lblPN", "PN, МПа", 110, 10, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 657 · 660 | AddCombo comp, "cboPN", 164, 8, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 659 · 662 | AddLabel comp, "lblKL", "Класс герм.", 10, 38, 70, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 660 · 663 | AddCombo comp, "cboKL", 84, 36, 140, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 662 · 665 | AddLabel comp, "lblTFrom", "от", 10, 66, 20, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 663 · 666 | AddTextIn comp.Designer, "txtTFrom", 34, 64, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 664 · 667 | AddLabel comp, "lblTTo", "до", 100, 66, 20, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 665 · 668 | AddTextIn comp.Designer, "txtTTo", 124, 64, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 666 · 669 | AddLabel comp, "lblTUnit", "°С", 190, 66, 20, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 668 · 671 | AddLabel comp, "lblKorp", "Корпус", 10, 94, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 669 · 672 | AddCombo comp, "cboKorp", 64, 92, 160, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 670 · 673 | AddLabel comp, "lblKlim", "Климат", 10, 122, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 671 · 674 | AddCombo comp, "cboKlim", 64, 120, 80, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 672 · 675 | AddLabel comp, "lblSred", "Среда", 10, 150, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 673 · 676 | AddTextIn comp.Designer, "txtSred", 64, 148, 160, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 675 · 678 | AddLabel comp, "lblJoin", "Присоед.", 10, 178, 50, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 676 · 679 | AddCombo comp, "cboJoin", 64, 176, 110, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 677 · 680 | AddTextIn comp.Designer, "txtThread", 180, 176, 90, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 678 · 681 | AddCombo comp, "cboThreadDir", 276, 176, 100, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 681 · 684 | Set f = AddFrame(comp.Designer, "fraMass", "Масса", 232, 6, 158, 112) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 684 · 687 | AddButton comp, "btnOK", "ОК", 200, 210, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmValveM | 685 · 688 | AddButton comp, "btnCancel", "Отмена", 295, 210, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BuildValveMassFrame | 692–693 · 695 | nameList = Array("lblMassCap", "txtBaseMass", "btnMassCat", "lblMassTotal", "lblDriveMass", "txtDriveMass", "btnMassDrive", "lblTotalMass", "txtTotalMass", "btnMassTotal") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BuildValveMassFrame | 699 · 702 | frameControl.Height = 182 | Создание и размещение штатных контролов формы |
| BuildValveMassFrame | 700 · 703 | widthInside = frameControl.Width - 16 | Создание и размещение штатных контролов формы |
| BuildValveMassFrame | 701 · 704 | For massIndex = 0 To 2 | Создание и размещение штатных контролов формы |
| BuildValveMassFrame | 702 · 705 | labelID = Choose(massIndex + 1, "lblMassCap", "lblDriveMass", "lblTotalMass") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BuildValveMassFrame | 703 · 706 | textID = Choose(massIndex + 1, "txtBaseMass", "txtDriveMass", "txtTotalMass") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BuildValveMassFrame | 704 · 707 | buttonID = Choose(massIndex + 1, "btnMassCat", "btnMassDrive", "btnMassTotal") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BuildValveMassFrame | 707 · 710 | topLine = 14 + massIndex * 53 | Создание и размещение штатных контролов формы |
| BuildValveMassFrame | 708 · 711 | AddLabelIn frameControl, labelID, labelCaption, 8, topLine, widthInside, 27 | Создание и размещение штатных контролов формы |
| BuildValveMassFrame | 709 · 712 | AddTextIn frameControl, textID, 8, topLine + 27, 55, 18 | Создание и размещение штатных контролов формы |
| BuildValveMassFrame | 710 · 713 | AddButtonIn frameControl, buttonID, "Расчётная", 67, topLine + 26, widthInside - 61, 20 | Создание и размещение штатных контролов формы |
| ArrangeValveDriveDesigner | 717 · 720 | If fieldControl.Top &gt;= 35 Then fieldControl.Top = fieldControl.Top + 28 | Создание и размещение штатных контролов формы |
| ArrangeValveDriveDesigner | 719 · 722 | quizTop = comp.Designer.Controls("btnOK").Top | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ArrangeValveDriveDesigner | 720 · 723 | comp.Designer.Controls("btnOK").Top = quizTop + 26 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ArrangeValveDriveDesigner | 721 · 724 | comp.Designer.Controls("btnCancel").Top = quizTop + 26 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ArrangeValveDriveDesigner | 723 · 726 | AddLabel comp, "lblDriveMode", "Тип управления", 10, 38, 104, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ArrangeValveDriveDesigner | 724 · 727 | AddCombo comp, "cboDrive", 116, 36, 108, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ArrangeValveDriveDesigner | 725 · 728 | With comp.Designer.Controls("cboDrive") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ArrangeValveDriveDesigner | 726 · 729 | .Width = 110 | Создание и размещение штатных контролов формы |
| ArrangeValveDriveDesigner | 727 · 730 | .ColumnCount = 2 | Создание и размещение штатных контролов формы |
| ArrangeValveDriveDesigner | 728 · 731 | .ColumnWidths = "110 pt;0 pt" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ArrangeValveDriveDesigner | 729 · 732 | .ListWidth = 145 | Создание и размещение штатных контролов формы |
| ArrangeValveDriveDesigner | 731 · 734 | AddLabel comp, "lblDriveQuiz", "Опросной лист", 10, quizTop + 3, 104, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ArrangeValveDriveDesigner | 732 · 735 | AddTextIn comp.Designer, "txtDriveQuiz", 116, quizTop, 230, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSpecFormat | 737 · 740 | Set comp = GetForm("frmSpecFormat") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSpecFormat | 739 · 742 | comp.Properties("Caption").value = "Формирование сводной спецификации" | Техническое состояние формы |
| Собрать_frmSpecFormat | 742 · 745 | AddLabel comp, "lblPrompt", "Выберите формат наименований позиций:", 12, 12, 340, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSpecFormat | 743 · 746 | AddLabel comp, "lblExpanded", "Развёрнутый — каждая характеристика с новой строки.", 12, 36, 340, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSpecFormat | 744 · 747 | AddLabel comp, "lblCompact", "Компактный — все характеристики последовательно, в одном абзаце.", 12, 54, 340, 25 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSpecFormat | 745 · 748 | AddButton comp, "btnExpanded", "Развёрнутый", 12, 87, 108, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSpecFormat | 746 · 749 | AddButton comp, "btnCompact", "Компактный", 127, 87, 108, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSpecFormat | 747 · 750 | AddButton comp, "btnCancel", "Отмена", 242, 87, 108, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSpecFormat | 748 · 751 | comp.Designer.Controls("btnCancel").Cancel = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 754 · 757 | Set comp = GetForm("frmSettings") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 756 · 759 | comp.Properties("Caption").value = "Настройки проекта" | Техническое состояние формы |
| Собрать_frmSettings | 759 · 762 | Set settingsTabs = comp.Designer.Controls.Add("Forms.MultiPage.1", "mpSettings", True) | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 760 · 763 | settingsTabs.Left = 12: settingsTabs.Top = 12 | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 761 · 764 | settingsTabs.Width = 450: settingsTabs.Height = 276 | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 762 · 765 | Set pathsPage = settingsTabs.Pages(0) | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 763 · 766 | Set displayPage = settingsTabs.Pages(1) | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 764 · 767 | pathsPage.Caption = "Расположение файлов" | Техническое состояние формы |
| Собрать_frmSettings | 765 · 768 | displayPage.Caption = "Оформление документов" | Техническое состояние формы |
| Собрать_frmSettings | 767 · 770 | releasePage.Caption = "Режим выпуска" | Техническое состояние формы |
| Собрать_frmSettings | 768 · 771 | AddLabelIn releasePage, "lblReleaseSignatures", "Графические подписи", 14, 18, 220, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 769 · 772 | AddSettingsSegment releasePage, "btnReleaseSignatures", "С подписями", 14, 41, 140 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 770 · 773 | AddLabelIn releasePage, "lblReleaseHelp", "Режим применяется при выпуске СО и ВТ.", 14, 75, 414, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 771 · 774 | AddLabelIn releasePage, "lblReleaseProtection", "Редактирование Word", 14, 166, 220, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 772 · 775 | releasePage.Controls("lblReleaseProtection").Visible = False | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 773 · 776 | With releasePage.Controls.Add("Forms.CheckBox.1", "chkReleaseProtection", True) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 774 · 777 | .Caption = "Защита документа от редактирования" | Техническое состояние формы |
| Собрать_frmSettings | 776 · 779 | .Left = 14: .Top = 188: .Width = 350: .Height = 20 | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 781 · 784 | For i = 0 To 2 | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 782 · 785 | topEdge = 18 + i * 58 | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 783 · 786 | AddLabelIn pathsPage, "lbl" & suffix(i), labelText(i), 14, topEdge, 412, 16 | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 784 · 787 | AddTextIn pathsPage, "txt" & suffix(i), 14, topEdge + 17, 342, 21 | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 785 · 788 | AddButtonIn pathsPage, "btnBrowse" & suffix(i), "Обзор…", 364, topEdge + 16, 62, 23 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 788 · 791 | AddLabelIn displayPage, "lblNameFormat", "Формат наименований арматуры", 14, 11, 412, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 789 · 792 | displayPage.Controls("lblNameFormat").Font.Bold = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 790 · 793 | AddLabelIn displayPage, "lblFormatSo", "Сводная спецификация", 14, 34, 196, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 791 · 794 | AddLabelIn displayPage, "lblFormatVt", "Ведомость трубопроводов", 14, 59, 196, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 792 · 795 | AddSettingsSegment displayPage, "btnSoExpanded", "Развёрнутый", 228, 29, 99 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 793 · 796 | AddSettingsSegment displayPage, "btnSoCompact", "Компактный", 327, 29, 99 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 794 · 797 | AddSettingsSegment displayPage, "btnVtExpanded", "Развёрнутый", 228, 54, 99 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 795 · 798 | AddSettingsSegment displayPage, "btnVtCompact", "Компактный", 327, 54, 99 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 797 · 800 | AddLabelIn displayPage, "lblPreviewHead", "Предварительный просмотр", 14, 87, 292, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 798 · 801 | displayPage.Controls("lblPreviewHead").Font.Bold = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 799 · 802 | AddSettingsSegment displayPage, "btnPreviewSo", "СО", 348, 81, 39 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 800 · 803 | AddSettingsSegment displayPage, "btnPreviewVt", "ВТ", 387, 81, 39 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 801 · 804 | AddLabelIn displayPage, "lblPreviewMode", "", 14, 106, 412, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 802 · 805 | displayPage.Controls("lblPreviewMode").ForeColor = RGB(84, 95, 109) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 803 · 806 | AddTextIn displayPage, "txtNamePreview", 14, 124, 412, 104 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 804 · 807 | Set previewBox = displayPage.Controls("txtNamePreview") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 811 · 814 | .BorderStyle = 1 | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 812 · 815 | .SpecialEffect = 0 | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 813 · 816 | .ScrollBars = 2 | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 814 · 817 | .Font.name = "Times New Roman" | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 815 · 818 | .Font.Size = 10 | Создание и размещение штатных контролов формы |
| Собрать_frmSettings | 817–818 · 820 | AddLabelIn displayPage, "lblPreviewHelp", "Настройки применяются при последующем формировании документов", 14, 234, 412, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 819 · 822 | displayPage.Controls("lblPreviewHelp").ForeColor = RGB(84, 95, 109) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 820 · 823 | AddButton comp, "btnSave", "ОК", 262, 299, 94, 25 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 821 · 824 | AddButton comp, "btnCancel", "Отмена", 368, 299, 94, 25 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 822 · 825 | comp.Designer.Controls("btnSave").Default = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmSettings | 823 · 826 | comp.Designer.Controls("btnCancel").Cancel = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| AddSettingsSegment | 829 · 832 | Set segment = host.Controls.Add("Forms.ToggleButton.1", segmentName, True) | Создание и размещение штатных контролов формы |
| AddSettingsSegment | 832 · 835 | segment.Width = segmentWidth: segment.Height = 21 | Создание и размещение штатных контролов формы |
| Собрать_frmExportResult | 837 · 840 | Set comp = GetForm("frmExportResult") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportResult | 839 · 842 | comp.Properties("Caption").value = "Результат выпуска документа" | Техническое состояние формы |
| Собрать_frmExportResult | 842 · 845 | AddTextIn comp.Designer, "txtReport", 12, 12, 590, 342 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportResult | 843 · 846 | Set reportText = comp.Designer.Controls("txtReport") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportResult | 845 · 848 | reportText.ScrollBars = 2 | Создание и размещение штатных контролов формы |
| Собрать_frmExportResult | 847 · 850 | AddButton comp, "btnCopy", "Копировать", 390, 365, 100, 25 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportResult | 848 · 851 | AddButton comp, "btnClose", "Закрыть", 500, 365, 100, 25 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportResult | 849 · 852 | AddButton comp, "btnProceed", "Да", 440, 365, 75, 25 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportResult | 850 · 853 | comp.Designer.Controls("btnProceed").Visible = False | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportResult | 851 · 854 | comp.Designer.Controls("btnClose").Cancel = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 856 · 859 | Set comp = GetForm("frmNonstandard") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 858 · 861 | comp.Properties("Caption").value = "Нестандартный элемент" | Техническое состояние формы |
| Собрать_frmNonstandard | 861 · 864 | AddLabel comp, "lblName", "Наименование", 12, 12, 460, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 862 · 865 | AddTextIn comp.Designer, "txtName", 12, 30, 470, 68 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 863 · 866 | comp.Designer.Controls("txtName").MultiLine = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 864 · 867 | comp.Designer.Controls("txtName").EnterKeyBehavior = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 865 · 868 | AddLabel comp, "lblUnit", "Единица измерения", 12, 108, 175, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 866 · 869 | AddTextIn comp.Designer, "txtUnit", 12, 126, 160, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 867 · 870 | AddLabel comp, "lblMass", "Масса единицы, кг", 200, 108, 175, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 868 · 871 | AddTextIn comp.Designer, "txtMass", 200, 126, 160, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 869 · 872 | AddLabel comp, "lblKind", "Тип элемента", 12, 154, 460, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 870 · 873 | AddCombo comp, "cboKind", 12, 174, 470, 22 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 871 · 874 | Set cbo = comp.Designer.Controls("cboKind") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 872 · 875 | cbo.ColumnCount = 2 | Создание и размещение штатных контролов формы |
| Собрать_frmNonstandard | 873 · 876 | cbo.ColumnWidths = "470 pt;0 pt" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 874 · 877 | AddButton comp, "btnSave", "Сохранить", 270, 218, 100, 25 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 875 · 878 | AddButton comp, "btnCancel", "Отмена", 382, 218, 100, 25 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmNonstandard | 876 · 879 | comp.Designer.Controls("btnCancel").Cancel = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 881 · 884 | Set comp = GetForm("frmElbow") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 883 · 886 | comp.Properties("Caption").value = "Отвод" | Техническое состояние формы |
| Собрать_frmElbow | 886 · 889 | AddLabel comp, "lblPrefix", "Отвод", 10, 42, 48, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 887 · 890 | AddCombo comp, "cboAngle", 62, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 888 · 891 | AddLabel comp, "lblDeg", "°", 118, 42, 10, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 889 · 892 | AddLabel comp, "lblDash0", "-", 130, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 890 · 893 | AddCombo comp, "cboD", 140, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 891 · 894 | AddLabel comp, "lblX", "х", 196, 42, 10, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 892 · 895 | AddCombo comp, "cboS", 208, 38, 54, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 893 · 896 | AddLabel comp, "lblDash1", "-", 264, 42, 8, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 894 · 897 | AddCombo comp, "cboSteel", 274, 38, 72, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 895 · 898 | AddLabel comp, "lblND", "", 352, 42, 150, 16 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 896 · 899 | AddCheck comp, "chkPodk", "Подконтрольная деталь (П)", 10, 66, 210, 18 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 897 · 900 | AddLabel comp, "lblPreview", "", 10, 92, 482, 36, 1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 898 · 901 | AddButton comp, "btnOK", "ОК", 322, 140, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmElbow | 899 · 902 | AddButton comp, "btnCancel", "Отмена", 417, 140, 85, 24 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportPick | 904 · 907 | Set comp = GetForm("frmExportPick") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportPick | 906 · 909 | comp.Properties("Caption").value = "Экспорт компонентов VBA" | Техническое состояние формы |
| Собрать_frmExportPick | 909 · 912 | Set lb = comp.Designer.Controls.Add("Forms.ListBox.1", "lbPick", True) | Создание и размещение штатных контролов формы |
| Собрать_frmExportPick | 910 · 913 | lb.Left = 8: lb.Top = 8: lb.Width = 356: lb.Height = 230 | Создание и размещение штатных контролов формы |
| Собрать_frmExportPick | 911 · 914 | lb.MultiSelect = 1 | Создание и размещение штатных контролов формы |
| Собрать_frmExportPick | 912 · 915 | lb.ColumnCount = 3 | Создание и размещение штатных контролов формы |
| Собрать_frmExportPick | 913 · 916 | lb.ColumnWidths = "170;70;60" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportPick | 914 · 917 | Set b = comp.Designer.Controls.Add("Forms.CommandButton.1", "btnAll", True) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportPick | 915 · 918 | b.Left = 8: b.Top = 246: b.Width = 70: b.Height = 22: b.Caption = "Все" | Техническое состояние формы |
| Собрать_frmExportPick | 916 · 919 | Set b = comp.Designer.Controls.Add("Forms.CommandButton.1", "btnNone", True) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportPick | 917 · 920 | b.Left = 84: b.Top = 246: b.Width = 70: b.Height = 22: b.Caption = "Снять" | Техническое состояние формы |
| Собрать_frmExportPick | 918 · 921 | Set b = comp.Designer.Controls.Add("Forms.CommandButton.1", "btnOK", True) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportPick | 919 · 922 | b.Left = 200: b.Top = 246: b.Width = 80: b.Height = 22: b.Caption = "Экспорт" | Техническое состояние формы |
| Собрать_frmExportPick | 920 · 923 | Set b = comp.Designer.Controls.Add("Forms.CommandButton.1", "btnCancel", True) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmExportPick | 921 · 924 | b.Left = 286: b.Top = 246: b.Width = 80: b.Height = 22: b.Caption = "Отмена" | Техническое состояние формы |
| Собрать_frmBoss | 927 · 930 | Set bossForm = GetForm("frmBoss") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 932 · 935 | AddLabel bossForm, "lblExec", "Исполнение", 84, 12, 72, 15 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 933 · 936 | AddLabel bossForm, "lblThread", "Резьба", 170, 12, 84, 15 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 934 · 937 | AddLabel bossForm, "lblLength", "Длина", 268, 12, 60, 15 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 935 · 938 | AddLabel bossForm, "lblSteel", "Сталь", 342, 12, 72, 15 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 936 · 939 | AddLabel bossForm, "lblPrefix", "Бобышка 1-", 12, 34, 72, 15 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 937 · 940 | AddCombo bossForm, "cboExec", 84, 30, 72, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 938 · 941 | AddLabel bossForm, "lblDash1", "-", 160, 34, 10, 15 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 939 · 942 | AddCombo bossForm, "cboThread", 170, 30, 84, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 940 · 943 | AddLabel bossForm, "lblDash2", "-", 258, 34, 10, 15 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 941 · 944 | AddCombo bossForm, "cboLength", 268, 30, 60, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 942 · 945 | AddLabel bossForm, "lblDash3", "-", 332, 34, 10, 15 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 943 · 946 | AddCombo bossForm, "cboSteel", 342, 30, 72, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 944 · 947 | AddLabel bossForm, "lblSuffix", "ОСТ 26.260.460-99", 422, 34, 110, 15 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 945 · 948 | AddLabel bossForm, "lblPreview", "", 12, 64, 520, 20 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 946 · 949 | AddButton bossForm, "btnSave", "Сохранить", 330, 112, 94, 25 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 947 · 950 | AddButton bossForm, "btnCancel", "Отмена", 436, 112, 94, 25 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Собрать_frmBoss | 948 · 951 | bossForm.Designer.Controls("btnCancel").Cancel = True | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modCategory

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SetClassGOST | 19 · 22 | modLayout.ShSv().Cells(s + 1, C_CLASS).value = ParseClassGOST(rawInput) | Операция реализации — см. условие и назначение процедуры |
| SetClassTRTS | 26 · 29 | modLayout.ShSv().Cells(s + 2, C_CLASS).value = ParseClassTRTS(rawInput) | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 44 · 47 | klass = Trim$(CStr(ws.Cells(s + 1, C_CLASS).value)) | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 45 · 48 | grp = Trim$(CStr(ws.Cells(s + 2, C_CLASS).value)) | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 46 · 49 | vac = (UCase$(stateCode) = "ВАКУУМ") | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 49 · 52 | press = ToDbl(ws.Cells(s + 3, C_D).value) | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 50 · 53 | temp = ToDbl(ws.Cells(s + 1, C_D).value) | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 54 · 57 | okG = False: catG = "" | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 58 · 61 | okG = (Len(catG) &gt; 0) | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 61 · 64 | WriteResult ws, s + 1, C_CATG, klass, IIf(okG, klass & " " & catG, klass), okG, Len(klass) = 0 | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 64 · 67 | okT = False: catT = "" | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 67 · 70 | catT = "не кат.": okT = True | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 70 · 73 | okT = (Len(catT) &gt; 0) | Операция реализации — см. условие и назначение процедуры |
| RecalcCategories | 73 · 76 | WriteResult ws, s + 2, C_CATT, grp, IIf(okT, grp & "-" & catT, grp), okT, Len(grp) = 0 | Операция реализации — см. условие и назначение процедуры |
| ApplyVacuumMode | 81 · 84 | vac = (UCase$(Trim$(CStr(ws.Cells(s, C_STATE).value))) = "ВАКУУМ") | Операция реализации — см. условие и назначение процедуры |
| ApplyVacuumMode | 84 · 87 | ws.Cells(s + 2, C_LABEL).value = "Рабочее разрежение, МПа:" | Операция реализации — см. условие и назначение процедуры |
| ApplyVacuumMode | 85 · 88 | ws.Cells(s + 3, C_LABEL).value = "Расчётное разрежение, МПа:" | Операция реализации — см. условие и назначение процедуры |
| ApplyVacuumMode | 87 · 90 | ws.Cells(s + 2, C_LABEL).value = "Рабочее давление, МПа:" | Операция реализации — см. условие и назначение процедуры |
| ApplyVacuumMode | 88 · 91 | ws.Cells(s + 3, C_LABEL).value = "Расчётное давление, МПа:" | Операция реализации — см. условие и назначение процедуры |
| ApplyVacuumMode | 98 · 101 | .ErrorMessage = "При вакууме разрешены только дробные значения строго от 0 до 1 (например 0,5)." | Операция реализации — см. условие и назначение процедуры |
| ApplyVacuumMode | 102 · 105 | .ErrorMessage = "Давление не может быть отрицательным. Допустимо от 0 и выше." | Операция реализации — см. условие и назначение процедуры |
| ApplyVacuumMode | 106 · 109 | .ErrorTitle = "Недопустимое значение" | Операция реализации — см. условие и назначение процедуры |
| WriteResult | 258 · 261 | ws.Cells(r, c).NumberFormat = "@" | Операция реализации — см. условие и назначение процедуры |
| ParseClassGOST | 269 · 272 | p = InStr(s, " ") | Операция реализации — см. условие и назначение процедуры |
| ParseClassTRTS | 275 · 278 | p = InStr(s, "-") | Операция реализации — см. условие и назначение процедуры |
| LoadDnMap | 293 · 296 | Set mDnMap = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| RowDN | 353 · 356 | v = ws.Cells(r, modLayout.col("DN")).value | Операция реализации — см. условие и назначение процедуры |
| RowDN | 357 · 360 | v = ws.Cells(r, modLayout.col("D")).value | Операция реализации — см. условие и назначение процедуры |

### modDB

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 4 · 7 | Private Const BASE_DIR_DEFAULT As String = "\Base\" | Параметр обработки, записи или диагностики в указанной процедуре |
| Объявления | 5 · 8 | Private Const SETTINGS_SH As String = "Настройки" | Именованная константа реализации или контракта модуля |
| Объявления | 6 · 9 | Private Const SETTINGS_CELL As String = "B1" | Именованная константа реализации или контракта модуля |
| Объявления | 7 · 10 | Private Const DIRECT_FILE As String = "direct.xlsx" | Именованная константа реализации или контракта модуля |
| Объявления | 8 · 11 | Private Const STOP_TABLE As String = "tSupportStops_36_146_88" | Параметр обработки, записи или диагностики в указанной процедуре |
| EnsureCache | 26 · 29 | Set mData = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| EnsureCache | 27 · 30 | Set mRows = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| EnsureCache | 28 · 31 | Set mCols = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| EnsureCache | 29 · 32 | Set mWhen = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| EnsureCache | 30 · 33 | Set mFileT = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| EnsureCache | 31 · 34 | Set mFileL = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| EnsureCache | 32 · 35 | Set mWarned = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| EnsureCache | 33 · 36 | Set mFull = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| TKey | 38 · 41 | TKey = LCase$(f) & "&#124;" & LCase$(t) | Параметр обработки, записи или диагностики в указанной процедуре |
| basePath | 48 · 51 | s = Replace(s, "/", "\") | Параметр обработки, записи или диагностики в указанной процедуре |
| basePath | 49 · 52 | If Len(s) &gt; 3 And Right$(s, 1) = "\" Then s = Left$(s, Len(s) - 1) | Параметр обработки, записи или диагностики в указанной процедуре |
| basePath | 50 · 53 | If StrComp(Mid$(s, InStrRev(s, "\") + 1), "Базы_для_сводной_таблицы", vbTextCompare) = 0 Then s = "" | Параметр обработки, записи или диагностики в указанной процедуре |
| basePath | 51 · 54 | basePath = ResolveProjectFolder(s, Mid$(BASE_DIR_DEFAULT, 2, Len(BASE_DIR_DEFAULT) - 2)) | Операция реализации — см. условие и назначение процедуры |
| basePath | 52 · 55 | If Right$(basePath, 1) &lt;&gt; "\" Then basePath = basePath & "\" | Операция реализации — см. условие и назначение процедуры |
| FindOpenBook | 59 · 62 | If StrComp(w.FullName, sPath, vbTextCompare) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| LoadTable | 66 · 69 | Private Sub LoadTable(ByVal fName As String, ByVal tName As String, Optional ByVal code As String = "") | Подбор или запись каталожной позиции по договору внутреннего массива |
| LoadTable | 75 · 78 | If Dir(sPath) = "" Then | Операция реализации — см. условие и назначение процедуры |
| LoadTable | 76 · 79 | Err.Raise vbObjectError + 10, , "Не найден файл:" & vbCrLf & sPath | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| LoadTable | 86–88 · 89 | Set wb = Application.Workbooks.Open(sPath, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False, Notify:=False, IgnoreReadOnlyRecommended:=True) | Операция реализации — см. условие и назначение процедуры |
| LoadTable | 92 · 95 | If nr = 0 Then Err.Raise vbObjectError + 710, , "Пустая таблица " & tName | Параметр обработки, записи или диагностики в указанной процедуре |
| LoadTable | 94 · 97 | nc = UBound(arr, 2) | Параметр обработки, записи или диагностики в указанной процедуре |
| LoadTable | 105 · 108 | If errN &lt;&gt; 0 Then Err.Raise errN, , errD | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| LoadTable | 116 · 119 | If mArrKey = k Then mArrKey = "" | Операция реализации — см. условие и назначение процедуры |
| TypeRow | 142 · 145 | Set mTypeRow = CreateObject("Scripting.Dictionary") | Проверка результата поиска или подготовка выборки |
| TypeRow | 143 · 146 | For r = 1 To SprRows("tTypes") | Проверка результата поиска или подготовка выборки |
| TypeRow | 145 · 148 | If Len(s) &gt; 0 Then mTypeRow(s) = r | Проверка результата поиска или подготовка выборки |
| TypeRow | 148–149 · 151 | If Not mTypeRow.Exists(code) Then Err.Raise vbObjectError + 3, , "В tTypes нет строки с кодом «" & code & "»." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| UseBase | 159–160 · 162 | If Len(f) = 0 Or f = "-" Then Err.Raise vbObjectError + 4, , "У типа «" & code & "» не задан файл базы." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| СброситьКэшБаз | 191 · 194 | mArrKey = "" | Операция реализации — см. условие и назначение процедуры |
| СброситьКэшБаз | 192 · 195 | mArrRows = 0 | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 211 · 214 | msg = "Папка баз: " & basePath() & vbCrLf & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 217 · 220 | If Err.Number &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 218 · 221 | msg = msg & CStr(sn(i)) & " -&gt; ОШИБКА: " & Err.Description & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 220 · 223 | nErr = nErr + 1 | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 222 · 225 | msg = msg & CStr(sn(i)) & " -&gt; " & nr & " строк" & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 223 · 226 | nOk = nOk + 1 | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 230 · 233 | For r = 1 To SprRows("tTypes") | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 233 · 236 | If Len(code) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 234 · 237 | If Len(f) = 0 Or f = "-" Then | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 235 · 238 | msg = msg & code & " -&gt; без файла (пропущен)" & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 239 · 242 | If Err.Number &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 240 · 243 | msg = msg & code & " -&gt; ОШИБКА: " & Err.Description & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 242 · 245 | nErr = nErr + 1 | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 244 · 247 | msg = msg & code & " -&gt; " & BRows() & " строк" & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 245 · 248 | nOk = nOk + 1 | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 253 · 256 | msg = msg & vbCrLf & "Таблиц загружено: " & nOk & ", ошибок: " & nErr | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 254 · 257 | msg = msg & vbCrLf & "Строк в памяти: " & total | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 255 · 258 | msg = msg & vbCrLf & "Время загрузки: " & Format(Timer - t0, "0.0") & " с" | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 258 · 261 | If Err.Number &lt;&gt; 0 Then msg = msg & vbCrLf & "СБОЙ: " & Err.Description | Операция реализации — см. условие и назначение процедуры |
| ЗагрузитьБазы | 259 · 262 | MsgBox msg, IIf(nErr &gt; 0, vbExclamation, vbInformation), "Загрузка баз" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ПроверитьБазы | 272 · 275 | msg = "Папка баз: " & basePath() & vbCrLf & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ПроверитьБазы | 273 · 276 | For r = 1 To SprRows("tTypes") | Операция реализации — см. условие и назначение процедуры |
| ПроверитьБазы | 277 · 280 | If Len(code) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ПроверитьБазы | 278 · 281 | If Len(f) = 0 Or f = "-" Then | Операция реализации — см. условие и назначение процедуры |
| ПроверитьБазы | 279 · 282 | msg = msg & code & ": без файла" & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ПроверитьБазы | 283 · 286 | msg = msg & code & ": " & mRows(k) & " строк, загружено " & Format(mWhen(k), "hh:nn:ss") | Операция реализации — см. условие и назначение процедуры |
| ПроверитьБазы | 286 · 289 | If Err.Number &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ПроверитьБазы | 287 · 290 | msg = msg & " &#124; файл недоступен" | Операция реализации — см. условие и назначение процедуры |
| ПроверитьБазы | 290 · 293 | msg = msg & " &#124; ФАЙЛ НОВЕЕ (" & Format(ft, "dd.mm hh:nn") & ") — обновите" | Операция реализации — см. условие и назначение процедуры |
| ПроверитьБазы | 292 · 295 | msg = msg & " &#124; актуально" | Операция реализации — см. условие и назначение процедуры |
| ПроверитьБазы | 297 · 300 | msg = msg & code & ": не загружено" & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ПроверитьБазы | 302 · 305 | MsgBox msg, vbInformation, "Состояние баз" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ПроверитьБазы | 305 · 308 | MsgBox msg & vbCrLf & "ОШИБКА: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FileSig | 310 · 313 | FileSig = CStr(FileDateTime(sPath)) & "&#124;" & CStr(FileLen(sPath)) | Операция реализации — см. условие и назначение процедуры |
| CheckFresh | 318 · 321 | If Len(sPath) = 0 Then Exit Sub | Параметр обработки, записи или диагностики в указанной процедуре |
| CheckFresh | 320 · 323 | If Len(cur) = 0 Then Exit Sub | Параметр обработки, записи или диагностики в указанной процедуре |
| CheckFresh | 321 · 324 | If cur = CStr(mFileT(k)) & "&#124;" & CStr(mFileL(k)) Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| CheckFresh | 326–328 · 329 | MsgBox "База устарела:" & vbCrLf & sPath & vbCrLf & vbCrLf & "Файл изменён после загрузки. Выполните «Обновить базы».", vbExclamation, "Базы устарели" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FindBaseTable | 338 · 341 | If StrComp(tbl.name, tableName, vbTextCompare) = 0 Then | Загрузка, нормализация и проверка структуры справочника |
| FindBaseTable | 344 · 347 | Err.Raise vbObjectError + 711, , wb.name & ": отсутствует таблица " & tableName | Загрузка, нормализация и проверка структуры справочника |
| CatalogFields | 350 · 353 | Case "PIPE_SMLS", "PIPE_SMLS_CD", "PIPE_WELD" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 351 · 354 | CatalogFields = "D&#124;S&#124;@DN&#124;Масса&#124;@Area&#124;@Volume&#124;" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 352 · 355 | If code = "PIPE_WELD" Then CatalogFields = CatalogFields & "НД_ТТ&#124;" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 353 · 356 | CatalogFields = CatalogFields & "Ключ" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 354 · 357 | Case "ELBOW", "ELBOW_1DN": CatalogFields = "Тип&#124;D&#124;S&#124;Угол&#124;@DN&#124;Масса&#124;Ключ&#124;Источник массы&#124;R" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 355 · 358 | Case "TEE": CatalogFields = "D&#124;S&#124;D1&#124;S1&#124;@DN&#124;F&#124;H&#124;r&#124;Масса&#124;Ключ&#124;Источник массы" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 356 · 359 | Case "TRANS": CatalogFields = "D&#124;S&#124;D1&#124;S1&#124;@DN&#124;L&#124;Масса&#124;Ключ&#124;Источник массы" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 357 · 360 | Case "CAP": CatalogFields = "@DN&#124;D&#124;S&#124;Масса&#124;H&#124;Ключ&#124;Источник массы" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 358 · 361 | Case "FLANGE": CatalogFields = "DN&#124;PN&#124;Тип&#124;Уплотнение&#124;Ряд&#124;Масса&#124;Ключ&#124;L" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 359 · 362 | Case "BLIND_FL": CatalogFields = "DN&#124;PN&#124;Ряд&#124;Уплотнение&#124;Масса&#124;Ключ&#124;L" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 360 · 363 | Case "BLIND_INT": CatalogFields = "Тип&#124;Исполнение&#124;DN&#124;PN&#124;Масса&#124;Ключ&#124;L" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 361 · 364 | Case "BOSS": CatalogFields = "Тип&#124;Исполнение&#124;Резьба&#124;L&#124;Масса&#124;Ключ" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 362 · 365 | Case "SUP_STOP": CatalogFields = "D&#124;Масса&#124;Ключ" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 363 · 366 | Case "SUP_KH", "SUP_KP", "SUP_TO", "SUP_HB", "SUP_VP": CatalogFields = "D&#124;Тип&#124;Исполнение&#124;Масса&#124;Ключ" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 364 · 367 | Case "VALVE", "VALVE_M", "GATE_VALVE_FL", "CHECK_VALVE_F" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 365 · 368 | CatalogFields = "Наименование&#124;DN&#124;PN&#124;Масса&#124;L&#124;Ключ&#124;Масса редуктора&#124;Масса электропривода&#124;Масса пневмопривода" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 368 · 371 | Case "tTypes": CatalogFields = "Код&#124;Наименование&#124;Маска&#124;НД_сорт&#124;НД_ТТ&#124;ЕдИзм&#124;Таблица&#124;Файл&#124;@Skip&#124;ПорядокТипа&#124;ГруппаИзделий" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 369 · 372 | Case "tD": CatalogFields = "D&#124;DN" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 370 · 373 | Case "tGroups": CatalogFields = "Группа" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 371 · 374 | Case "tSteels": CatalogFields = "Сталь" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 372 · 375 | Case "tNormDocs": CatalogFields = "Префикс" | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogFields | 373 · 376 | Case Else: Err.Raise vbObjectError + 712, , "Нет схемы таблицы " & tableName | Схема внутреннего массива или обязательный состав каталожного ключа |
| CatalogData | 382 · 385 | Set headers = CreateObject("Scripting.Dictionary") | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 383 · 386 | Set keys = CreateObject("Scripting.Dictionary") | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 388 · 391 | names = Split(CatalogFields(tbl.name, code), "&#124;") | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 389 · 392 | If Len(code) &gt; 0 Then keyFields = Split(KeyColumns(code), "&#124;") | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 391 · 394 | ReDim result(1 To tbl.ListRows.count, 1 To UBound(names) + 1) | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 394–395 · 397 | If Left$(title, 1) &lt;&gt; "@" And Not headers.Exists(title) Then Err.Raise vbObjectError + 713, , tbl.name & ": нет столбца " & title | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 402 · 405 | Case "@Skip" | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 403 · 406 | Case "@DN" | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 404 · 407 | diameter = CDbl(raw(i, headers("D"))) | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 412 · 415 | Case "Сталь", "Исполнение", "Резьба", "Тип": v = Trim$(CStr(v)) | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 413 · 416 | Case "НД_ТТ", "НД_сорт" | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 414 · 417 | If Trim$(CStr(v)) = "—" Then v = "" | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 415 · 418 | Case "Ключ", "Код" | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 416 · 419 | If Len(Trim$(CStr(v))) = 0 Or keys.Exists(CStr(v)) Then GoTo invalidValue | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 417 · 420 | If title = "Ключ" And Left$(v, Len(code) + 1) &lt;&gt; code & "&#124;" Then GoTo invalidValue | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 419 · 422 | Case "Масса редуктора", "Масса электропривода", "Масса пневмопривода" | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 420 · 423 | If CStr(v) &lt;&gt; "—" Then | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 422 · 425 | If CDbl(v) &lt;= 0 Then GoTo invalidValue | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 424 · 427 | Case "Масса", "R", "D", "S", "D1", "S1", "L", "H", "F", "Угол", "DN", "PN" | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 426 · 429 | If CDbl(v) &lt;= 0 Then GoTo invalidValue | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 429 · 432 | result(i, j + 1) = v | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 431 · 434 | If Len(code) &gt; 0 Then | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 436 · 439 | Case "Тип", "Исполнение", "Резьба", "Уплотнение" | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 437 · 440 | expectedKey = expectedKey & "&#124;" & CStr(v) | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 439 · 442 | expectedKey = expectedKey & "&#124;" & NumKey(v) | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 442 · 445 | title = "Ключ" | Загрузка, нормализация и проверка структуры справочника |
| CatalogData | 449 · 452 | Err.Raise vbObjectError + 714, , tbl.name & ", строка " & i & ": проверьте поле " & title | Загрузка, нормализация и проверка структуры справочника |
| SupportStopMass | 465 · 468 | fileName = TypeField("SUP_KH", 8) | Загрузка, нормализация и проверка структуры справочника |
| SupportStopMass | 467 · 470 | If Not mData.Exists(cacheKey) Then LoadTable fileName, STOP_TABLE, "SUP_STOP" | Загрузка, нормализация и проверка структуры справочника |
| SupportStopMass | 471 · 474 | If data(i, 3) = "SUP_STOP&#124;" & NumKey(diameter) Then | Загрузка, нормализация и проверка структуры справочника |
| SupportStopMass | 472 · 475 | SupportStopMass = CDbl(data(i, 2)) | Загрузка, нормализация и проверка структуры справочника |
| SupportStopMass | 476 · 479 | Err.Raise vbObjectError + 715, , "Нет упора для D=" & NumTxt(diameter) | Загрузка, нормализация и проверка структуры справочника |
| KeyColumns | 482 · 485 | Case "PIPE_SMLS", "PIPE_SMLS_CD", "PIPE_WELD", "CAP": KeyColumns = "D&#124;S" | Схема внутреннего массива или обязательный состав каталожного ключа |
| KeyColumns | 483 · 486 | Case "ELBOW", "ELBOW_1DN": KeyColumns = "D&#124;S&#124;Угол" | Схема внутреннего массива или обязательный состав каталожного ключа |
| KeyColumns | 484 · 487 | Case "TEE": KeyColumns = "D&#124;S&#124;D1&#124;S1" | Схема внутреннего массива или обязательный состав каталожного ключа |
| KeyColumns | 485 · 488 | Case "TRANS": KeyColumns = "D&#124;S&#124;D1&#124;S1&#124;L" | Схема внутреннего массива или обязательный состав каталожного ключа |
| KeyColumns | 486 · 489 | Case "SUP_STOP": KeyColumns = "D" | Схема внутреннего массива или обязательный состав каталожного ключа |
| KeyColumns | 487 · 490 | Case "SUP_KH", "SUP_KP", "SUP_HB", "SUP_VP", "SUP_TO": KeyColumns = "D&#124;Исполнение" | Схема внутреннего массива или обязательный состав каталожного ключа |
| KeyColumns | 488 · 491 | Case "FLANGE": KeyColumns = "DN&#124;PN&#124;Тип&#124;Ряд&#124;Уплотнение" | Схема внутреннего массива или обязательный состав каталожного ключа |
| KeyColumns | 489 · 492 | Case "BLIND_FL": KeyColumns = "DN&#124;PN&#124;Ряд&#124;Уплотнение" | Схема внутреннего массива или обязательный состав каталожного ключа |
| KeyColumns | 490 · 493 | Case "BLIND_INT": KeyColumns = "Тип&#124;Исполнение&#124;DN&#124;PN" | Схема внутреннего массива или обязательный состав каталожного ключа |
| KeyColumns | 491 · 494 | Case "BOSS": KeyColumns = "Тип&#124;Исполнение&#124;Резьба&#124;L" | Схема внутреннего массива или обязательный состав каталожного ключа |
| KeyColumns | 492 · 495 | Case "VALVE", "VALVE_M", "GATE_VALVE_FL", "CHECK_VALVE_F": KeyColumns = "DN&#124;PN" | Схема внутреннего массива или обязательный состав каталожного ключа |
| KeyColumns | 493 · 496 | Case Else: Err.Raise vbObjectError + 717, , "Нет правила ключа " & code | Схема внутреннего массива или обязательный состав каталожного ключа |

### modEngine

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| NumKey | 13 · 16 | NumKey = Replace(NumTxt(v), ",", ".") | Операция реализации — см. условие и назначение процедуры |
| TokPodk | 17 · 20 | If isPodk Then TokPodk = "П " Else TokPodk = "" | Операция реализации — см. условие и назначение процедуры |
| TokSteelSeg | 21 · 24 | If Len(Trim$(st)) = 0 Or Trim$(st) = "20" Then | Операция реализации — см. условие и назначение процедуры |
| TokSteelSeg | 22 · 25 | TokSteelSeg = "" | Операция реализации — см. условие и назначение процедуры |
| TokSteelSeg | 24 · 27 | TokSteelSeg = "-" & st | Операция реализации — см. условие и назначение процедуры |
| TypeField | 31 · 34 | TypeField = CStr(SprVal("tTypes", TypeRow(code), colNo)) | Операция реализации — см. условие и назначение процедуры |
| BuildFromDict | 39–42 · 42 | aliases = Array("GRP&#124;ГруппаПоставки", "ST&#124;Сталь", "TTG&#124;НД_ТТ_каталога", "ANG&#124;Угол", "P&#124;Подкладное", "STSEG&#124;СуффиксСтали", "BR&#124;Ответвление", "EXEC&#124;Исполнение", "FIX&#124;Упор", "Упл&#124;Уплотнение", "ГрК&#124;ГруппаКонтроля", "TYP&#124;Тип", "THREAD&#124;Резьба", "T&#124;S", "T1&#124;S1") | Подстановка полей действующей маски и совместимость обозначений |
| BuildFromDict | 44 · 47 | pair = Split(token, "&#124;") | Подстановка полей действующей маски и совместимость обозначений |
| BuildFromDict | 45 · 48 | If tk.Exists(pair(0)) Then m = Replace(m, "{" & pair(1) & "}", CStr(tk(pair(0)))) | Подстановка полей действующей маски и совместимость обозначений |
| BuildFromDict | 47 · 50 | m = Replace(m, "{НД_сорт}", TypeField(code, 4)) | Подстановка полей действующей маски и совместимость обозначений |
| BuildFromDict | 48 · 51 | m = Replace(m, "{НД_ТТ}", TypeField(code, 5)) | Подстановка полей действующей маски и совместимость обозначений |
| BuildFromDict | 50 · 53 | m = Replace(m, "{ДлинаПриНеоднозначности}", "") | Подстановка полей действующей маски и совместимость обозначений |
| OpenByType | 94 · 97 | Set fVM = VBA.UserForms.Add("frmValveM") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| OpenByType | 114 · 117 | Case Else: MsgBox "Неизвестный код [" & code & "]" & vbCrLf & CharCodes(code), vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| PickAndOpen | 125 · 128 | If Len(code) = 0 Then Exit Sub | Параметр обработки, записи или диагностики в указанной процедуре |
| CharCodes | 134 · 137 | For i = 1 To Len(s) | Операция реализации — см. условие и назначение процедуры |
| ДиагностикаКода | 142 · 145 | For r = 1 To SprRows("tTypes") | Операция реализации — см. условие и назначение процедуры |
| ДиагностикаКода | 144 · 147 | msg = msg & r & ": [" & c & "] len=" & Len(c) & " -&gt; " & CharCodes(c) & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ДиагностикаКода | 146 · 149 | MsgBox msg, vbInformation, "Коды в tTypes" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BlindFlRow | 153–154 · 156 | Public Function BlindFlRow(ByVal dn As Double, ByVal pn As Double, Optional ByVal surfaceCode As String = "", Optional ByVal seriesNo As Long = 1) As Long | Значение необязательного аргумента — контракт существующих вызовов |
| BlindFlRow | 156 · 159 | key = "BLIND_FL&#124;" & NumKey(dn) & "&#124;" & NumKey(pn) & "&#124;" & seriesNo & "&#124;" | Подбор или запись каталожной позиции по договору внутреннего массива |
| BlindFlRow | 157 · 160 | UseBase "BLIND_FL" | Проверка результата поиска или подготовка выборки |
| BlindFlRow | 159 · 162 | If Left$(CStr(BVal(r, 6)), Len(key)) = key Then | Подбор или запись каталожной позиции по договору внутреннего массива |
| BlindIntExists | 172 · 175 | UseBase "BLIND_INT" | Проверка результата поиска или подготовка выборки |
| BlindFlExists | 187 · 190 | UseBase "BLIND_FL" | Проверка результата поиска или подготовка выборки |
| FlangeExists | 203 · 206 | u = IIf(Left$(upl, 1) = "E", "E", "B") | Проверка результата поиска или подготовка выборки |
| FlangeExists | 204 · 207 | UseBase "FLANGE" | Проверка результата поиска или подготовка выборки |

### modEngineBosses

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| WriteBoss | 27 · 30 | If h &lt;= 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 28 · 31 | UseBase "BOSS" | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 30 · 33 | If StrComp(CStr(BVal(i, 6)), "BOSS&#124;1&#124;" & bossExec & "&#124;" & bossThread & "&#124;" & bossLength, vbTextCompare) = 0 Then | Подбор или запись каталожной позиции по договору внутреннего массива |
| WriteBoss | 35 · 38 | If bossRow = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 45 · 48 | If Not preserveName Then ws.Cells(r, col("Наименование")).Value2 = bossDesignation | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 46 · 49 | ws.Cells(r, col("Ед.изм.")).Value2 = bossUnit | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 47 · 50 | ws.Cells(r, col("Тип")).Value2 = "BOSS" | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 48 · 51 | ws.Cells(r, col("Исполн")).Value2 = bossExec | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 49 · 52 | ws.Cells(r, col("ПарамАрм")).Value2 = bossThread | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 50 · 53 | ws.Cells(r, col("Длина")).Value2 = CLng(bossLength) | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 51 · 54 | ws.Cells(r, col("Сталь")).Value2 = bossSteel | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 52 · 55 | ws.Cells(r, col("Группа")).Value2 = bossGroup | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 53 · 56 | ws.Cells(r, col("КлючБазы")).Value2 = bossBaseKey | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 54 · 57 | ws.Cells(r, col("КлючПозиции")).Value2 = bossBaseKey & "&#124;" & bossSteel | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 55 · 58 | ws.Cells(r, col("ПорядокГруппы")).Value2 = bossPriority | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 56 · 59 | ws.Cells(r, col("Масса 1 ед")).Value2 = bossMass | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 57 · 60 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 58 · 61 | ws.Cells(r, col("Статус")).Value2 = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 59 · 62 | If VarType(ws.Cells(r, col("№ввода")).Value2) = vbEmpty Then ws.Cells(r, col("№ввода")).Value2 = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WriteBoss | 66 · 69 | If Not preserveName Then MsgBox "Не удалось записать бобышку: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modEngineFittings

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| WriteElbowEx | 34 · 37 | If h = 0 Then Err.Raise vbObjectError + 30, , "Строка " & r & " не входит в блок позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteElbowEx | 38 · 41 | ws.Cells(r, col("Наименование")).value = ElbowDesEx(code, d, s, ang, st, podk) | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 40 · 43 | ws.Cells(r, col("Тип")).value = code | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 41 · 44 | ws.Cells(r, col("D")).value = d | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 42 · 45 | ws.Cells(r, col("S")).value = s | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 43 · 46 | ws.Cells(r, col("Угол")).value = ang | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 44 · 47 | ws.Cells(r, col("Сталь")).value = st | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 45 · 48 | ws.Cells(r, col("Подк")).value = IIf(podk, "П", "") | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 47 · 50 | ws.Cells(r, col("КлючПозиции")).value = code & "&#124;" & NumKey(d) & "&#124;" & NumKey(s) & "&#124;" & NumKey(ang) & "&#124;" & st & "&#124;" & IIf(podk, "П", "-") | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 50 · 53 | If CStr(BVal(k, 7)) = code & "&#124;" & NumKey(d) & "&#124;" & NumKey(s) & "&#124;90" Then | Подбор или запись каталожной позиции по договору внутреннего массива |
| WriteElbowEx | 52 · 55 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 59 · 62 | ws.Cells(r, col("Статус")).value = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 61 · 64 | ws.Cells(r, col("Масса 1 ед")).value = "нет в базе" | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 62 · 65 | ws.Cells(r, col("Статус")).value = "НЕТ В БАЗЕ" | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 64 · 67 | If IsEmpty(ws.Cells(r, col("№ввода")).value) Then | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 65 · 68 | ws.Cells(r, col("№ввода")).value = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 70 · 73 | If Err.Number &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 72 · 75 | ShSv().Cells(r, col("Статус")).value = "ОШИБКА" | Операция реализации — см. условие и назначение процедуры |
| WriteElbowEx | 75 · 78 | MsgBox "Ошибка записи: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteElbow | 81 · 84 | WriteElbowEx tgt, "ELBOW", d, s, ang, st, podk | Операция реализации — см. условие и назначение процедуры |
| TeeRow | 88 · 91 | UseBase "TEE" | Проверка результата поиска или подготовка выборки |
| TeeRow | 90 · 93 | If CStr(BVal(r, 10)) = "TEE&#124;" & NumKey(d) & "&#124;" & NumKey(t) & "&#124;" & NumKey(d1) & "&#124;" & NumKey(T1) Then | Подбор или запись каталожной позиции по договору внутреннего массива |
| TeeRow | 94 · 97 | TeeRow = 0 | Проверка результата поиска или подготовка выборки |
| TeePositionRow | 99 · 102 | d = CDbl(ws.Cells(r, col("D")).Value2) | Проверка результата поиска или подготовка выборки |
| TeePositionRow | 100 · 103 | t = CDbl(ws.Cells(r, col("S")).Value2) | Проверка результата поиска или подготовка выборки |
| TeePositionRow | 101 · 104 | d1 = CDbl(ws.Cells(r, col("D2")).Value2) | Проверка результата поиска или подготовка выборки |
| TeePositionRow | 102 · 105 | T1 = CDbl(ws.Cells(r, col("S2")).Value2) | Проверка результата поиска или подготовка выборки |
| TeePositionRow | 103 · 106 | If d1 = 0 Then d1 = d | Проверка результата поиска или подготовка выборки |
| TeePositionRow | 105 · 108 | If d &gt; 0 And t &gt; 0 And d1 &gt; 0 And T1 &gt; 0 Then TeePositionRow = TeeRow(d, t, d1, T1) | Проверка результата поиска или подготовка выборки |
| TeeDes | 115 · 118 | If Abs(CDbl(d1) - CDbl(d)) &lt; 0.001 Then | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 133 · 136 | If h = 0 Then Err.Raise vbObjectError + 30, , "Строка " & r & " не входит в блок позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteTee | 135 · 138 | If k = 0 Then Err.Raise vbObjectError + 31, , "Нет такого тройника в базе tTees." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteTee | 136 · 139 | UseBase "TEE" | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 139 · 142 | ws.Cells(r, col("Наименование")).value = TeeDes(d, t, d1, T1, st, podk) | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 141 · 144 | ws.Cells(r, col("Тип")).value = "TEE" | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 142 · 145 | ws.Cells(r, col("D")).value = d | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 143 · 146 | ws.Cells(r, col("S")).value = t | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 144 · 147 | ws.Cells(r, col("D2")).value = d1 | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 145 · 148 | ws.Cells(r, col("S2")).value = T1 | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 146 · 149 | ws.Cells(r, col("Сталь")).value = st | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 147 · 150 | ws.Cells(r, col("Подк")).value = IIf(podk, "П", "") | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 148 · 151 | ws.Cells(r, col("КлючБазы")).value = "TEE&#124;" & NumKey(d) & "&#124;" & NumKey(t) & "&#124;" & NumKey(d1) & "&#124;" & NumKey(T1) | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 149 · 152 | ws.Cells(r, col("КлючПозиции")).value = ws.Cells(r, col("КлючБазы")).value & "&#124;" & st & "&#124;" & IIf(podk, "П", "-") | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 152 · 155 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 154 · 157 | ws.Cells(r, col("Статус")).value = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 155 · 158 | If IsEmpty(ws.Cells(r, col("№ввода")).value) Then | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 156 · 159 | ws.Cells(r, col("№ввода")).value = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WriteTee | 162 · 165 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка записи: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FittingValues | 176 · 179 | For i = 0 To 3 | Проверка результата поиска или подготовка выборки |
| FittingValues | 184 · 187 | If matching And teeMode &lt;&gt; 0 Then | Проверка результата поиска или подготовка выборки |
| FittingValues | 185 · 188 | If teeMode = 1 Then | Проверка результата поиска или подготовка выборки |
| TransRow | 209 · 212 | UseBase "TRANS" | Проверка результата поиска или подготовка выборки |
| TransRow | 211 · 214 | If CStr(BVal(r, 8)) = "TRANS&#124;" & NumKey(d) & "&#124;" & NumKey(t) & "&#124;" & NumKey(d1) & "&#124;" & NumKey(T1) & "&#124;" & NumKey(L) Then | Подбор или запись каталожной позиции по договору внутреннего массива |
| TransRow | 215 · 218 | TransRow = 0 | Проверка результата поиска или подготовка выборки |
| WriteTrans | 234–236 · 237 | Public Sub WriteTrans(ByVal tgt As Range, ByVal d As Double, ByVal t As Double, ByVal d1 As Double, ByVal T1 As Double, ByVal L As Double, ByVal st As String, ByVal podk As Boolean, Optional ByVal transExec As String = "К") | Значение необязательного аргумента — контракт существующих вызовов |
| WriteTrans | 244 · 247 | If h = 0 Then Err.Raise vbObjectError + 30, , "Строка " & r & " не входит в блок позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteTrans | 248 · 251 | If k = 0 Then Err.Raise vbObjectError + 32, , "Нет такого перехода в базе tTransitions." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteTrans | 250 · 253 | UseBase "TRANS" | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 253 · 256 | ws.Cells(r, col("Наименование")).value = TransNameWithExec(TransDes(d, t, d1, T1, st, podk, L, lMulti), transExec) | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 255 · 258 | ws.Cells(r, col("Тип")).value = "TRANS" | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 256 · 259 | ws.Cells(r, col("Исполн")).value = transExec | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 257 · 260 | ws.Cells(r, col("D")).value = d | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 258 · 261 | ws.Cells(r, col("S")).value = t | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 259 · 262 | ws.Cells(r, col("D2")).value = d1 | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 260 · 263 | ws.Cells(r, col("S2")).value = T1 | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 261 · 264 | ws.Cells(r, col("Длина")).value = L | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 262 · 265 | ws.Cells(r, col("Сталь")).value = st | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 263 · 266 | ws.Cells(r, col("Подк")).value = IIf(podk, "П", "") | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 264–265 · 267 | ws.Cells(r, col("КлючБазы")).value = "TRANS&#124;" & NumKey(d) & "&#124;" & NumKey(t) & "&#124;" & NumKey(d1) & "&#124;" & NumKey(T1) & "&#124;" & NumKey(L) | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 266 · 269 | ws.Cells(r, col("КлючПозиции")).value = ws.Cells(r, col("КлючБазы")).value & "&#124;" & st & "&#124;" & IIf(podk, "П", "-") & "&#124;" & transExec | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 269 · 272 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 271 · 274 | ws.Cells(r, col("Статус")).value = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 272 · 275 | If IsEmpty(ws.Cells(r, col("№ввода")).value) Then | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 273 · 276 | ws.Cells(r, col("№ввода")).value = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WriteTrans | 279 · 282 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка записи: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДиагностикаПереходов | 284 · 287 | UseBase "TRANS" | Операция реализации — см. условие и назначение процедуры |
| ДиагностикаПереходов | 285 · 288 | msg = "tTransitions: " & BRows() & " строк" & vbCrLf & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ДиагностикаПереходов | 286 · 289 | For r = 1 To 10 | Операция реализации — см. условие и назначение процедуры |
| ДиагностикаПереходов | 291 · 294 | msg = msg & vbCrLf & "Толщины для D=426: " & c.count & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ДиагностикаПереходов | 293 · 296 | msg = msg & v & " " | Операция реализации — см. условие и назначение процедуры |
| ДиагностикаПереходов | 295 · 298 | MsgBox msg, vbInformation, "Диагностика переходов" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| CapRow | 302 · 305 | key = "CAP&#124;" & NumKey(d) & "&#124;" & NumKey(t) | Проверка результата поиска или подготовка выборки |
| CapRow | 303 · 306 | UseBase "CAP" | Проверка результата поиска или подготовка выборки |
| CapRow | 307 · 310 | CapRow = 0 | Проверка результата поиска или подготовка выборки |
| WriteCap | 330 · 333 | If h = 0 Then Err.Raise vbObjectError + 30, , "Строка " & r & " не входит в блок позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteCap | 332 · 335 | If k = 0 Then Err.Raise vbObjectError + 35, , "Нет такой заглушки в базе tCaps." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteCap | 333 · 336 | UseBase "CAP" | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 336 · 339 | ws.Cells(r, col("Наименование")).value = CapDes(d, t, st, podk) | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 338 · 341 | ws.Cells(r, col("Тип")).value = "CAP" | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 339 · 342 | ws.Cells(r, col("D")).value = d | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 340 · 343 | ws.Cells(r, col("S")).value = t | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 342 · 345 | ws.Cells(r, col("Сталь")).value = st | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 343 · 346 | ws.Cells(r, col("Подк")).value = IIf(podk, "П", "") | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 345 · 348 | ws.Cells(r, col("КлючБазы")).value = "CAP&#124;" & NumKey(d) & "&#124;" & NumKey(t) | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 346 · 349 | ws.Cells(r, col("КлючПозиции")).value = ws.Cells(r, col("КлючБазы")).value & "&#124;" & st & "&#124;" & IIf(podk, "П", "-") | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 349 · 352 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 351 · 354 | ws.Cells(r, col("Статус")).value = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 352 · 355 | If IsEmpty(ws.Cells(r, col("№ввода")).value) Then ws.Cells(r, col("№ввода")).value = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WriteCap | 357 · 360 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка записи: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteTransExec | 380 · 383 | WriteTrans tgt, d, t, d1, T1, L, st, podk, IIf(UCase$(Trim$(exec)) = "Э", "Э", "К") | Операция реализации — см. условие и назначение процедуры |

### modEngineFlanges

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| FlangeValues | 10 · 13 | UseBase "FLANGE" | Проверка результата поиска или подготовка выборки |
| FlangeRow | 28 · 31 | UseBase "FLANGE" | Проверка результата поиска или подготовка выборки |
| FlangeRow | 29 · 32 | key = "FLANGE&#124;" & NumKey(dn) & "&#124;" & NumKey(pn) & "&#124;" & Format$(CLng(typ), "00") & "&#124;1&#124;" & surface | Подбор или запись каталожной позиции по договору внутреннего массива |
| FlangeRow | 31 · 34 | If CStr(BVal(i, 7)) = key Then FlangeRow = i: Exit Function | Подбор или запись каталожной позиции по договору внутреннего массива |
| WriteFlange | 59 · 62 | If h = 0 Then Err.Raise vbObjectError + 30, , "Строка " & r & " не входит в блок позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteFlange | 61 · 64 | If k = 0 Then Err.Raise vbObjectError + 32, , "Нет такого фланца в базе tFlanges." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteFlange | 62 · 65 | UseBase "FLANGE" | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 65 · 68 | ws.Cells(r, col("Наименование")).value = FlangeDes(dn, pn, typ, upl, st, grk) | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 67 · 70 | ws.Cells(r, col("Тип")).value = "FLANGE" | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 68 · 71 | ws.Cells(r, col("DN")).value = dn | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 69 · 72 | ws.Cells(r, col("PN")).value = pn | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 70 · 73 | ws.Cells(r, col("ТипФ")).value = typ | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 71 · 74 | ws.Cells(r, col("Ряд")).value = 1 | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 72 · 75 | ws.Cells(r, col("УплПов")).value = upl | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 73 · 76 | ws.Cells(r, col("Сталь")).value = st | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 74 · 77 | ws.Cells(r, col("ГрК")).value = grk | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 75 · 78 | ws.Cells(r, col("КлючБазы")).value = BVal(k, 7) | Подбор или запись каталожной позиции по договору внутреннего массива |
| WriteFlange | 76 · 79 | ws.Cells(r, col("КлючПозиции")).value = ws.Cells(r, col("КлючБазы")).value & "&#124;" & st & "&#124;" & grk | Подбор или запись каталожной позиции по договору внутреннего массива |
| WriteFlange | 79 · 82 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 80 · 83 | ws.Cells(r, col("DNсорт")).value = dn | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 81 · 84 | ws.Cells(r, col("Статус")).value = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 82 · 85 | If IsEmpty(ws.Cells(r, col("№ввода")).value) Then | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 83 · 86 | ws.Cells(r, col("№ввода")).value = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WriteFlange | 89 · 92 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка записи: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteBlindFl | 114 · 117 | If h = 0 Then Err.Raise vbObjectError + 30, , "Строка " & r & " не входит в блок позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteBlindFl | 116 · 119 | If k = 0 Then Err.Raise vbObjectError + 36, , "В базе нет фланцевой заглушки DN " & dn & ", PN " & pn & ", поверхность " & upl & "." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteBlindFl | 117 · 120 | UseBase "BLIND_FL" | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 120 · 123 | ws.Cells(r, col("Наименование")).value = BlindFlDes(dn, pn, upl, 1, st, grk) | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 122 · 125 | ws.Cells(r, col("Тип")).value = "BLIND_FL" | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 123 · 126 | ws.Cells(r, col("DN")).value = dn | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 124 · 127 | ws.Cells(r, col("PN")).value = pn | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 125 · 128 | ws.Cells(r, col("УплПов")).value = upl | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 126 · 129 | ws.Cells(r, col("Ряд")).value = 1 | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 127 · 130 | ws.Cells(r, col("Сталь")).value = st | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 128 · 131 | ws.Cells(r, col("ГрК")).value = grk | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 129 · 132 | ws.Cells(r, col("КлючБазы")).value = BVal(k, 6) | Подбор или запись каталожной позиции по договору внутреннего массива |
| WriteBlindFl | 130 · 133 | ws.Cells(r, col("КлючПозиции")).value = ws.Cells(r, col("КлючБазы")).value & "&#124;" & st & "&#124;" & grk | Подбор или запись каталожной позиции по договору внутреннего массива |
| WriteBlindFl | 133 · 136 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 134 · 137 | ws.Cells(r, col("DNсорт")).value = dn | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 135 · 138 | ws.Cells(r, col("Статус")).value = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 136 · 139 | If IsEmpty(ws.Cells(r, col("№ввода")).value) Then ws.Cells(r, col("№ввода")).value = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WriteBlindFl | 141 · 144 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка записи: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BlindIntExecBase | 147 · 150 | If isTurn Then BlindIntExecBase = "Поворотная заглушка" Else BlindIntExecBase = "Заглушка с хвостовиком" | Операция реализации — см. условие и назначение процедуры |
| BlindIntRow | 153 · 156 | key = "BLIND_INT&#124;" & typ & "&#124;" & BlindIntExecBase(isTurn) & "&#124;" & NumKey(dn) & "&#124;" & NumKey(pn) | Проверка результата поиска или подготовка выборки |
| BlindIntRow | 154 · 157 | UseBase "BLIND_INT" | Проверка результата поиска или подготовка выборки |
| BlindIntRow | 158 · 161 | BlindIntRow = 0 | Проверка результата поиска или подготовка выборки |
| WriteBlindInt | 182 · 185 | If h = 0 Then Err.Raise vbObjectError + 30, , "Строка " & r & " не входит в блок позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteBlindInt | 184 · 187 | If k = 0 Then Err.Raise vbObjectError + 37, , "Нет такой заглушки в базе tBlinds_Int." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteBlindInt | 185 · 188 | UseBase "BLIND_INT" | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 188 · 191 | ws.Cells(r, col("Наименование")).value = BlindIntDes(typ, dn, pn, st, isTurn) | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 190 · 193 | ws.Cells(r, col("Тип")).value = "BLIND_INT" | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 191 · 194 | ws.Cells(r, col("ТипФ")).value = typ | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 192 · 195 | ws.Cells(r, col("Исполн")).value = BlindIntExecBase(isTurn) | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 193 · 196 | ws.Cells(r, col("DN")).value = dn | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 194 · 197 | ws.Cells(r, col("PN")).value = pn | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 195 · 198 | ws.Cells(r, col("Сталь")).value = st | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 196 · 199 | ws.Cells(r, col("КлючБазы")).value = "BLIND_INT&#124;" & typ & "&#124;" & BlindIntExecBase(isTurn) & "&#124;" & NumKey(dn) & "&#124;" & NumKey(pn) | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 197 · 200 | ws.Cells(r, col("КлючПозиции")).value = ws.Cells(r, col("КлючБазы")).value & "&#124;" & st | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 200 · 203 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 201 · 204 | ws.Cells(r, col("DNсорт")).value = dn | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 202 · 205 | ws.Cells(r, col("Статус")).value = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 203 · 206 | If IsEmpty(ws.Cells(r, col("№ввода")).value) Then ws.Cells(r, col("№ввода")).value = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WriteBlindInt | 208 · 211 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка записи: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modEngineLists

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| PipeValues | 9 · 12 | UseBase "PIPE_SMLS" | Проверка результата поиска или подготовка выборки |
| PipeValues | 12 · 15 | If fField &gt; 0 Then ok = (Abs(CDbl(BVal(r, fField)) - CDbl(fVal)) &lt; 0.001) | Проверка результата поиска или подготовка выборки |
| BaseValues | 30 · 33 | If f1 &gt; 0 Then | Проверка результата поиска или подготовка выборки |
| BaseValues | 33 · 36 | ok = (Abs(CDbl(cv) - CDbl(v1)) &lt; 0.001) | Проверка результата поиска или подготовка выборки |
| BaseValues | 38 · 41 | If ok And f2 &gt; 0 Then | Проверка результата поиска или подготовка выборки |
| BaseValues | 41 · 44 | ok = (Abs(CDbl(cv) - CDbl(v2)) &lt; 0.001) | Проверка результата поиска или подготовка выборки |
| FillList | 61 · 64 | cbo.ColumnCount = 2 | Операция реализации — см. условие и назначение процедуры |
| FillList | 62 · 65 | cbo.ColumnWidths = ";0 pt" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FillList | 63 · 66 | cbo.TextColumn = 1 | Операция реализации — см. условие и назначение процедуры |
| FillList | 64 · 67 | cbo.BoundColumn = 2 | Операция реализации — см. условие и назначение процедуры |
| FillList | 66 · 69 | If c.count = 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| FillList | 67 · 70 | ReDim arr(1 To c.count) | Операция реализации — см. условие и назначение процедуры |
| FillList | 68 · 71 | n = 0 | Операция реализации — см. условие и назначение процедуры |
| FillList | 71 · 74 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| FillList | 75 · 78 | If n = 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| FillList | 77 · 80 | For j = i + 1 To n | Операция реализации — см. условие и назначение процедуры |
| FillList | 86 · 89 | cbo.List(cbo.ListCount - 1, 1) = NumTxt(arr(i)) | Операция реализации — см. условие и назначение процедуры |
| FillFromTable | 96 · 99 | For r = 1 To SprRows(tName) | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 107 · 110 | cbo.ColumnCount = 2 | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 108 · 111 | cbo.ColumnWidths = "0 pt;220 pt" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FillTypes | 109 · 112 | n = 0 | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 110 · 113 | ReDim codes(1 To SprRows("tTypes")) | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 111 · 114 | ReDim names(1 To SprRows("tTypes")) | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 112 · 115 | ReDim ords(1 To SprRows("tTypes")) | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 113 · 116 | ReDim grps(1 To SprRows("tTypes")) | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 114 · 117 | For r = 1 To SprRows("tTypes") | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 117 · 120 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 122 · 125 | If Len(g) = 0 Then g = "Прочее" | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 127 · 130 | For j = i + 1 To n | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 136 · 139 | curG = "" | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 141 · 144 | cbo.List(cbo.ListCount - 1, 1) = "— " & UCase$(curG) & " —" | Операция реализации — см. условие и назначение процедуры |
| FillTypes | 144 · 147 | cbo.List(cbo.ListCount - 1, 1) = "    " & names(i) | Операция реализации — см. условие и назначение процедуры |
| BNum | 154–155 · 157 | Err.Raise vbObjectError + 60, , "База " & ctx & ": строка " & r & ", колонка " & c & " — не число («" & CStr(v) & "»). Исправьте базу." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SelectFittingValue | 162 · 165 | For i = 0 To fittingCombo.ListCount - 1 | Операция реализации — см. условие и назначение процедуры |
| SelectFittingValue | 163 · 166 | If StrComp(CStr(fittingCombo.List(i)), fittingValue, vbTextCompare) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| SelectFittingValue | 168 · 171 | fittingCombo.ListIndex = -1 | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modEnginePipes

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| PipeRowEx | 11 · 14 | If CStr(BVal(r, IIf(code = "PIPE_WELD", 8, 7))) = code & "&#124;" & NumKey(d) & "&#124;" & NumKey(s) Then | Подбор или запись каталожной позиции по договору внутреннего массива |
| PipeRowEx | 15 · 18 | PipeRowEx = 0 | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 43 · 46 | If h = 0 Then Err.Raise vbObjectError + 30, , "Строка " & r & " не входит в блок позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WritePipeEx | 47 · 50 | ws.Cells(r, col("Наименование")).value = PipeDes(code, d, s, grp, st) | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 49 · 52 | ws.Cells(r, col("Тип")).value = code | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 50 · 53 | ws.Cells(r, col("D")).value = d | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 51 · 54 | ws.Cells(r, col("S")).value = s | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 52 · 55 | ws.Cells(r, col("Группа")).value = grp | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 53 · 56 | ws.Cells(r, col("Сталь")).value = st | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 54 · 57 | ws.Cells(r, col("КлючБазы")).value = code & "&#124;" & NumKey(d) & "&#124;" & NumKey(s) | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 55 · 58 | ws.Cells(r, col("КлючПозиции")).value = ws.Cells(r, col("КлючБазы")).value & "&#124;" & grp & "&#124;" & st | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 58 · 61 | If k &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 60 · 63 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 67 · 70 | ws.Cells(r, col("Статус")).value = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 69 · 72 | ws.Cells(r, col("Масса 1 ед")).value = "нет в базе" | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 70 · 73 | ws.Cells(r, col("Статус")).value = "НЕТ В БАЗЕ" | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 72 · 75 | If IsEmpty(ws.Cells(r, col("№ввода")).value) Then ws.Cells(r, col("№ввода")).value = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 76 · 79 | If Err.Number &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 78 · 81 | ShSv().Cells(r, col("Статус")).value = "ОШИБКА" | Операция реализации — см. условие и назначение процедуры |
| WritePipeEx | 81 · 84 | MsgBox "Ошибка записи: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WritePipe | 87 · 90 | WritePipeEx tgt, "PIPE_SMLS", d, s, grp, st | Операция реализации — см. условие и назначение процедуры |

### modEngineSupports

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SupportExec | 16 · 19 | s = Replace(s, "А", "АС") | Операция реализации — см. условие и назначение процедуры |
| SupportExec | 17 · 20 | s = Replace(s, "Б", "БС") | Операция реализации — см. условие и назначение процедуры |
| SupportExec | 19 · 22 | If holes Then s = s & "О" | Операция реализации — см. условие и назначение процедуры |
| SupportExec | 20 · 23 | If waste Then s = s & "в" | Операция реализации — см. условие и назначение процедуры |
| SupportKey | 27–28 · 30 | If Left$(sCode, 4) &lt;&gt; "SUP_" Then Err.Raise vbObjectError + 34, , "Код опоры должен начинаться с SUP_: " & sCode | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SupportKey | 32 · 35 | SupportKey = sCode & "&#124;" & NumKey(d) & "&#124;" & s | Подбор или запись каталожной позиции по договору внутреннего массива |
| WriteSupport | 58 · 61 | If h = 0 Then Err.Raise vbObjectError + 30, , "Строка " & r & " не входит в блок позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteSupport | 76 · 79 | ws.Cells(r, col("Наименование")).value = desc | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 78 · 81 | ws.Cells(r, col("Тип")).value = sCode | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 79 · 82 | ws.Cells(r, col("D")).value = d | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 80 · 83 | ws.Cells(r, col("Исполн")).value = exec | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 81 · 84 | ws.Cells(r, col("Сталь")).value = steel | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 82 · 85 | ws.Cells(r, col("КлючБазы")).value = dbKey | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 83 · 86 | ws.Cells(r, col("КлючПозиции")).value = dbKey & "&#124;" & exec & "&#124;" & steel & IIf(fixed, "&#124;У", "") | Подбор или запись каталожной позиции по договору внутреннего массива |
| WriteSupport | 86 · 89 | ws.Cells(r, col("Масса 1 ед")).value = mass | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 87 · 90 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 88 · 91 | ws.Cells(r, col("Статус")).value = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 90 · 93 | ws.Cells(r, col("Масса 1 ед")).value = "нет в базе" | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 91 · 94 | ws.Cells(r, col("Статус")).value = "НЕТ В БАЗЕ" | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 93 · 96 | If IsEmpty(ws.Cells(r, col("№ввода")).value) Then | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 94 · 97 | ws.Cells(r, col("№ввода")).value = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 99 · 102 | If Err.Number &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 101 · 104 | ShSv().Cells(r, col("Статус")).value = "ОШИБКА" | Операция реализации — см. условие и назначение процедуры |
| WriteSupport | 104 · 107 | MsgBox "Ошибка записи: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modEngineValves

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| PnMpa | 8 · 11 | PnMpa = Replace(CStr(pnBase / 10), ".", ",") | Операция реализации — см. условие и назначение процедуры |
| ArmRow | 17 · 20 | If CStr(BVal(r, 6)) = code & "&#124;" & NumKey(dn) & "&#124;" & NumKey(pn) Then | Подбор или запись каталожной позиции по договору внутреннего массива |
| ArmRow | 21 · 24 | ArmRow = 0 | Проверка результата поиска или подготовка выборки |
| ValveRow | 25 · 28 | ValveRow = ArmRow("VALVE", dn, pn) | Проверка результата поиска или подготовка выборки |
| ValveDes | 33 · 36 | ReDim lines(0 To 20) | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 41 · 44 | ValveDes = lines(0) & vbLf & lines(1) | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 45 · 48 | If Len(Trim$(tFrom)) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 50 · 53 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 55 · 58 | If Len(params) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 58 · 61 | If UBound(p) &gt;= 17 Then | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 67 · 70 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 71 · 74 | If UBound(p) &gt;= 19 Then | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 72 · 75 | Select Case p(19) | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 77 · 80 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 83 · 86 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 89 · 92 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 93 · 96 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 97 · 100 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| ValveDes | 103 · 106 | ReDim Preserve lines(0 To n - 1) | Операция реализации — см. условие и назначение процедуры |
| ValveMDes | 114 · 117 | If Len(params) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ValveMDes | 116 · 119 | If UBound(p) &gt;= 6 Then j = p(6) | Операция реализации — см. условие и назначение процедуры |
| ValveMDes | 117 · 120 | If UBound(p) &gt;= 7 Then th = p(7) | Операция реализации — см. условие и назначение процедуры |
| ValveMDes | 118 · 121 | If UBound(p) &gt;= 8 Then tD = p(8) | Операция реализации — см. условие и назначение процедуры |
| ValveMDes | 120 · 123 | ReDim lines(0 To 8) | Операция реализации — см. условие и назначение процедуры |
| ValveMDes | 126 · 129 | ValveMDes = lines(0) & vbLf & lines(1) | Операция реализации — см. условие и назначение процедуры |
| ValveMDes | 134 · 137 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| ValveMDes | 136 · 139 | If Len(Trim$(tFrom)) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| ValveMDes | 141 · 144 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| ValveMDes | 145 · 148 | ReDim Preserve lines(0 To n - 1) | Операция реализации — см. условие и назначение процедуры |
| ValveTemperature | 150 · 153 | ValveTemperature = Replace(Replace(Trim$(entered), ".", ","), ChrW(8722), "-") | Операция реализации — см. условие и назначение процедуры |
| WriteValve | 157 · 160 | WriteValveEx tgt, "VALVE", dn, pn, kl, tFrom, tTo, korp, klim, sred, upl, params | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 160–167 · 163 | Public Sub WriteValveEx(ByVal tgt As Range, ByVal code As String, ByVal dn As Double, ByVal pn As Double, ByVal kl As String, ByVal tFrom As String, ByVal tTo As String, ByVal korp As String, ByVal klim As String, ByVal sred As String, ByVal upl As String, ByVal params As String, Optional ByVal baseMassOverride As Variant = Empty, Optional ByVal blindSurface As String = "", Optional ByVal driveMode As Long = 0, Optional ByVal quiz As Variant, Optional ByVal massEdits As Variant) | Значение необязательного аргумента — контракт существующих вызовов |
| WriteValveEx | 178 · 181 | If h = 0 Then Err.Raise vbObjectError + 30, , "Строка " & r & " не входит в блок позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteValveEx | 182 · 185 | driveMode = 0 | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 183 · 186 | blindSurface = "" | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 188 · 191 | hasBase = (mBase &gt; 0) | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 191 · 194 | If CDbl(baseMassOverride) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 200 · 203 | If hasBase Then paramsFull = params & "&#124;" & NumKey(mBase) | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 201 · 204 | If Len(blindSurface) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 202 · 205 | If Not hasBase Then paramsFull = paramsFull & "&#124;" | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 203 · 206 | paramsFull = paramsFull & "&#124;" & blindSurface | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 206 · 209 | paramsFull = ValveParamsWithDrive(paramsFull, driveMode, 20) | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 210 · 213 | If Not IsEmpty(massEdits(0)) Then hasBase = True | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 218 · 221 | ws.Cells(r, col("Тип")).value = code | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 219 · 222 | ws.Cells(r, col("DN")).value = dn | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 220 · 223 | ws.Cells(r, col("PN")).value = pn | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 223 · 226 | ws.Cells(r, col("DNсорт")).value = dn | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 224 · 227 | ws.Cells(r, col("ПарамАрм")).value = paramsFull | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 225 · 228 | ws.Cells(r, col("КлючБазы")).value = code & "&#124;" & NumKey(dn) & "&#124;" & NumKey(pn) | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 227 · 230 | ws.Cells(r, 3).NumberFormat = "@" | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 228 · 231 | ws.Cells(r, 3).Value2 = CStr(quiz) | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 234 · 237 | ws.Cells(r, col("Масса 1 ед")).value = mass | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 235 · 238 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 236 · 239 | ws.Cells(r, col("Статус")).value = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 238 · 241 | ws.Cells(r, col("Масса 1 ед")).value = "нет в базе" | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 239 · 242 | ws.Cells(r, col("Статус")).value = "НЕТ В БАЗЕ" | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 245 · 248 | If Len(missK) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 246 · 249 | ws.Cells(r, col("Статус")).value = "НЕТ В БАЗЕ" | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 247–249 · 250 | MsgBox "Комплект арматуры не найден в базах:" & vbCrLf & vbCrLf & missK & vbCrLf & "Масса посчитана без этих позиций и занижена." & vbCrLf & "Строка помечена «НЕТ В БАЗЕ».", vbExclamation, "Комплект не найден" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteValveEx | 252 · 255 | If IsEmpty(ws.Cells(r, col("№ввода")).value) Then ws.Cells(r, col("№ввода")).value = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WriteValveEx | 259 · 262 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка записи: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteValveM | 262–267 · 265 | Public Sub WriteValveM(ByVal tgt As Range, ByVal dn As Double, ByVal pn As Double, ByVal kl As String, ByVal tFrom As String, ByVal tTo As String, ByVal korp As String, ByVal klim As String, ByVal sred As String, ByVal params As String, Optional ByVal baseMassOverride As Variant = Empty, Optional ByVal driveMode As Long = 0, Optional ByVal quiz As Variant, Optional ByVal massEdits As Variant) | Значение необязательного аргумента — контракт существующих вызовов |
| WriteValveM | 277 · 280 | If h = 0 Then Err.Raise vbObjectError + 30, , "Строка " & r & " не входит в блок позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteValveM | 279 · 282 | mBase = ValveBaseMass("VALVE_M", dn, pn) | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 280 · 283 | hasBase = (mBase &gt; 0) | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 283 · 286 | If CDbl(baseMassOverride) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 291 · 294 | If hasBase Then paramsFull = params & "&#124;" & NumKey(mBase) | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 293 · 296 | paramsFull = ValveParamsWithDrive(paramsFull, driveMode, 10) | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 295 · 298 | paramsFull = AppendMassEdits("VALVE_M", paramsFull, massEdits) | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 297 · 300 | If Not IsEmpty(massEdits(0)) Then hasBase = True | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 305 · 308 | ws.Cells(r, col("Тип")).value = "VALVE_M" | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 306 · 309 | ws.Cells(r, col("DN")).value = dn | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 307 · 310 | ws.Cells(r, col("PN")).value = pn | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 308 · 311 | k = ArmRow("VALVE_M", dn, pn) | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 310 · 313 | ws.Cells(r, col("DNсорт")).value = dn | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 311 · 314 | ws.Cells(r, col("ПарамАрм")).value = paramsFull | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 312 · 315 | ws.Cells(r, col("КлючБазы")).value = "VALVE_M&#124;" & NumKey(dn) & "&#124;" & NumKey(pn) | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 314 · 317 | ws.Cells(r, 3).NumberFormat = "@" | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 315 · 318 | ws.Cells(r, 3).Value2 = CStr(quiz) | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 321 · 324 | ws.Cells(r, col("Масса 1 ед")).value = FinalValveMass(mBase, ValveDriveMass("VALVE_M", dn, pn, driveMode), massEdits) | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 322 · 325 | ws.Cells(r, col("Масса 1 ед")).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 323 · 326 | ws.Cells(r, col("Статус")).value = "ОК" | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 325 · 328 | ws.Cells(r, col("Масса 1 ед")).value = "нет в базе" | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 326 · 329 | ws.Cells(r, col("Статус")).value = "НЕТ В БАЗЕ" | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 329 · 332 | If IsEmpty(ws.Cells(r, col("№ввода")).value) Then ws.Cells(r, col("№ввода")).value = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| WriteValveM | 336 · 339 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка записи: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ValveBaseMass | 342 · 345 | If k = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMass | 350 · 353 | If Len(Trim$(params)) = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMass | 351 · 354 | p = Split(params, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMass | 352 · 355 | If UBound(p) &lt; 17 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMass | 353 · 356 | If p(7) = "1" Then | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMass | 354 · 357 | UseBase "BLIND_INT" | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMass | 364 · 367 | If p(10) = "1" Then | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMass | 365 · 368 | UseBase "BLIND_FL" | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMass | 375 · 378 | If p(12) = "1" Then | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMass | 376 · 379 | nFl = IIf(p(10) = "1", 1, 2) | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMass | 377 · 380 | flUpl = IIf(Left$(upl, 1) = "E", "E", "B") | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMass | 378 · 381 | UseBase "FLANGE" | Операция реализации — см. условие и назначение процедуры |
| ValveMass | 396 · 399 | If b &lt;= 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 404 · 407 | If Len(Trim$(params)) = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 405 · 408 | p = Split(params, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 406 · 409 | If UBound(p) &lt; 17 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 407 · 410 | If p(7) = "1" Then | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 409 · 412 | UseBase "BLIND_INT" | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 415–416 · 418 | If Not found Then res = res & "  - заглушка межфланцевая тип 1, " & p(8) & ", DN" & NumTxt(dn) & " PN" & NumTxt(pn) & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 418 · 421 | If p(10) = "1" Then | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 420 · 423 | UseBase "BLIND_FL" | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 426–427 · 429 | If Not found Then res = res & "  - заглушка фланцевая Ряд 1, DN" & NumTxt(dn) & " PN" & NumTxt(pn) & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 429 · 432 | If p(12) = "1" Then | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 430 · 433 | nFl = IIf(p(10) = "1", 1, 2) | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 431 · 434 | flUpl = IIf(Left$(upl, 1) = "E", "E", "B") | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 433 · 436 | UseBase "FLANGE" | Операция реализации — см. условие и назначение процедуры |
| ValveKomplMissing | 440–442 · 443 | If Not found Then res = res & "  - фланец тип " & p(13) & ", упл. " & flUpl & ", DN" & NumTxt(dn) & " PN" & NumTxt(pn) & " (" & nFl & " шт.)" & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ValveTypography | 460 · 463 | Case Left$(lines(i), 17) = "Температура рабоч" | Операция реализации — см. условие и назначение процедуры |
| ValveTypography | 461 · 464 | lines(i) = Replace(Replace(lines(i), " — ", " – ", 1, 1), ChrW(8722), "-") | Операция реализации — см. условие и назначение процедуры |
| ValveTypography | 462–466 · 465 | Case InStr(1, lines(i), "Тип управления", vbTextCompare) = 1, InStr(1, lines(i), "Тип присоединения", vbTextCompare) = 1, InStr(1, lines(i), "Материал корпуса", vbTextCompare) = 1, InStr(1, lines(i), "Рабочая среда", vbTextCompare) = 1, InStr(1, lines(i), "Уплотнительн", vbTextCompare) = 1 | Операция реализации — см. условие и назначение процедуры |
| ValveTypography | 467 · 470 | lines(i) = Replace(lines(i), " — ", " – ", 1, 1) | Операция реализации — см. условие и назначение процедуры |
| CheckValveParams | 475 · 478 | parts = Split(params, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| CheckValveParams | 476 · 479 | ReDim Preserve parts(0 To 17) | Операция реализации — см. условие и назначение процедуры |
| CheckValveParams | 477 · 480 | parts(7) = "0" | Операция реализации — см. условие и назначение процедуры |
| CheckValveParams | 478 · 481 | parts(8) = "" | Операция реализации — см. условие и назначение процедуры |
| CheckValveParams | 479 · 482 | parts(9) = "" | Операция реализации — см. условие и назначение процедуры |
| CheckValveParams | 480 · 483 | parts(10) = "0" | Операция реализации — см. условие и назначение процедуры |
| CheckValveParams | 481 · 484 | parts(11) = "" | Операция реализации — см. условие и назначение процедуры |
| CheckValveParams | 482 · 485 | CheckValveParams = Join(parts, "&#124;") | Операция реализации — см. условие и назначение процедуры |

### modExporter

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 3 | Private Const SELF_NAME As String = "modExporter" | Именованная константа реализации или контракта модуля |
| ExportProjectCode | 13 | If ThisWorkbook.path = "" Then | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 14 | MsgBox "Сначала сохраните книгу на диск!", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ExportProjectCode | 17 | basePath = ThisWorkbook.path & "\VBA_Export\" | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 20 | ReDim names(1 To ThisWorkbook.VBProject.VBComponents.count) | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 21 | ReDim kinds(1 To ThisWorkbook.VBProject.VBComponents.count) | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 22 | ReDim lines(1 To ThisWorkbook.VBProject.VBComponents.count) | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 23 | n = 0 | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 25 | If StrComp(vbComp.name, SELF_NAME, vbTextCompare) &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 26 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 32 | If n = 0 Then MsgBox "Нет компонентов для экспорта.", vbInformation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ExportProjectCode | 36 | Set frm = VBA.UserForms.Add("frmExportPick") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ExportProjectCode | 37 | Set lb = frm.Controls("lbPick") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ExportProjectCode | 41 | lb.List(i - 1, 1) = kinds(i) | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 42 | lb.List(i - 1, 2) = CStr(lines(i)) | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 44 | frm.tag = "" | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 46 | doExport = (frm.tag = "OK") | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 48 | cnt = 0 | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 49 | For i = 0 To lb.ListCount - 1 | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 51 | k = i + 1 | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 52 | outDir = basePath & SubFolder(kinds(k)) & "\" | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 54–55 | WriteUtf8 outDir & names(k) & ".txt", Header(names(k), kinds(k)) & ComponentBody(ThisWorkbook.VBProject.VBComponents(names(k))) | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 56 | cnt = cnt + 1 | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCode | 62–63 | MsgBox "Экспортировано компонентов: " & cnt & vbCrLf & "Путь: " & basePath, vbInformation, "Экспорт VBA" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SortComponents | 70 | For j = i + 1 To n | Операция реализации — см. условие и назначение процедуры |
| SortKey | 86 | Case Else: o = 4 | Операция реализации — см. условие и назначение процедуры |
| SortKey | 88 | SortKey = CStr(o) & "&#124;" & LCase$(name) | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCodeCombined | 97 | If ThisWorkbook.path = "" Then | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCodeCombined | 98 | MsgBox "Сначала сохраните книгу на диск!", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ExportProjectCodeCombined | 101 | basePath = ThisWorkbook.path & "\VBA_Export\" | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCodeCombined | 104 | If StrComp(vbComp.name, SELF_NAME, vbTextCompare) &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCodeCombined | 108 | nMod = nMod + 1: sbMod = sbMod & Header(vbComp.name, "Module") & body | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCodeCombined | 110 | nFrm = nFrm + 1: sbFrm = sbFrm & Header(vbComp.name, "Form") & body | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCodeCombined | 112 | nDoc = nDoc + 1: sbDoc = sbDoc & Header(vbComp.name, "Document") & body | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCodeCombined | 116 | WriteUtf8 basePath & "1_Modules.txt", sbMod | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCodeCombined | 117 | WriteUtf8 basePath & "2_Forms.txt", sbFrm | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCodeCombined | 118 | WriteUtf8 basePath & "3_Sheets_Book.txt", sbDoc | Операция реализации — см. условие и назначение процедуры |
| ExportProjectCodeCombined | 119–123 | MsgBox "Готово:" & vbCrLf & "1_Modules.txt     - модулей: " & nMod & vbCrLf & "2_Forms.txt       - форм: " & nFrm & vbCrLf & "3_Sheets_Book.txt - листов и книга: " & nDoc & vbCrLf & vbCrLf & "Путь: " & basePath, vbInformation, "Экспорт VBA" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| KindName | 132 | Case Else: KindName = "Other" | Операция реализации — см. условие и назначение процедуры |
| SubFolder | 141 | Case Else: SubFolder = "Other" | Операция реализации — см. условие и назначение процедуры |
| Header | 146–148 | Header = String(78, "=") & vbCrLf & "COMPONENT: " & nm & "   TYPE: " & kind & vbCrLf & String(78, "=") & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ComponentBody | 154 | If cm.CountOfLines &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ComponentBody | 155 | ComponentBody = cm.lines(1, cm.CountOfLines) & vbCrLf & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| ComponentBody | 157 | ComponentBody = "(пусто)" & vbCrLf & vbCrLf | Операция реализации — см. условие и назначение процедуры |
| WriteUtf8 | 163 | Set st = CreateObject("ADODB.Stream") | Операция реализации — см. условие и назначение процедуры |
| WriteUtf8 | 164 | st.Type = 2 | Операция реализации — см. условие и назначение процедуры |
| WriteUtf8 | 165 | st.Charset = "utf-8" | Операция реализации — см. условие и назначение процедуры |
| WriteUtf8 | 168 | st.Position = 0 | Операция реализации — см. условие и назначение процедуры |
| WriteUtf8 | 169 | st.Type = 1 | Операция реализации — см. условие и назначение процедуры |
| WriteUtf8 | 170 | st.Position = 3 | Операция реализации — см. условие и назначение процедуры |
| WriteUtf8 | 171 | Set bin = CreateObject("ADODB.Stream") | Операция реализации — см. условие и назначение процедуры |
| WriteUtf8 | 172 | bin.Type = 1 | Операция реализации — см. условие и назначение процедуры |
| WriteUtf8 | 176 | bin.SaveToFile filePath, 2 | Операция реализации — см. условие и назначение процедуры |
| EnsureFolderExists | 183 | If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1) | Проверка результата поиска или подготовка выборки |
| EnsureFolderExists | 184 | If Dir(p, vbDirectory) = "" Then MkDir p | Проверка результата поиска или подготовка выборки |

### modExportResult

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| BeginExportResult | 6 · 9 | Set mExportIssues = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| AddExportIssue | 13 · 16 | Set details = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| PositiveCellValue | 23 · 26 | If rawValue &gt; 0 Then PositiveCellValue = CDbl(rawValue) | Операция реализации — см. условие и назначение процедуры |
| ReportAreaLabel | 29 · 32 | If sectionRow &lt;= 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ReportAreaLabel | 30 · 33 | areaText = CStr(ws.Cells(sectionRow, 1).Value2) | Операция реализации — см. условие и назначение процедуры |
| ReportAreaLabel | 31 · 34 | productText = CStr(ws.Cells(sectionRow, 2).Value2) | Операция реализации — см. условие и назначение процедуры |
| ReportAreaLabel | 32 · 35 | ReportAreaLabel = productText & " / " & areaText | Операция реализации — см. условие и назначение процедуры |
| QuantityIssue | 37 · 40 | QuantityIssue = "ошибка формулы" | Операция реализации — см. условие и назначение процедуры |
| QuantityIssue | 39 · 42 | QuantityIssue = "количество не указано" | Операция реализации — см. условие и назначение процедуры |
| QuantityIssue | 41 · 44 | If Len(Trim$(rawQty)) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| QuantityIssue | 42 · 45 | QuantityIssue = "количество не указано" | Операция реализации — см. условие и назначение процедуры |
| QuantityIssue | 44 · 47 | QuantityIssue = "некорректное значение" | Операция реализации — см. условие и назначение процедуры |
| QuantityIssue | 49 · 52 | If rawQty = 0 Then QuantityIssue = "количество равно нулю" | Операция реализации — см. условие и назначение процедуры |
| QuantityIssue | 50 · 53 | If rawQty &lt; 0 Then QuantityIssue = "отрицательное количество" | Операция реализации — см. условие и назначение процедуры |
| QuantityIssue | 52 · 55 | QuantityIssue = "некорректное значение" | Операция реализации — см. условие и назначение процедуры |
| ReviewReportPosition | 62 · 65 | If sectionRow &gt; 0 Then location = ReportAreaLabel(ws, sectionRow) & ", " | Операция реализации — см. условие и назначение процедуры |
| ReviewReportPosition | 63 · 66 | location = location & "строка " & r & ": " & Replace(Replace(itemName, vbCr, ""), vbLf, " ") | Операция реализации — см. условие и назначение процедуры |
| ReviewReportPosition | 64–65 · 67 | If Len(qtyIssueText) &gt; 0 Then AddExportIssue "Количество отсутствует или некорректно", location & " — " & qtyIssueText | Операция реализации — см. условие и назначение процедуры |
| ReviewReportPosition | 66 · 69 | If Not massOK And massColumn &gt; 0 Then AddExportIssue "Масса единицы отсутствует или некорректна", location | Операция реализации — см. условие и назначение процедуры |
| ReviewReportPosition | 67 · 70 | If Len(Trim$(quizText)) = 0 And ValveDrivePowered(ValvePositionDrive(ws, r)) Then | Операция реализации — см. условие и назначение процедуры |
| ReviewReportPosition | 68 · 71 | AddExportIssue "Отсутствуют номера опросных листов", location | Операция реализации — см. условие и назначение процедуры |
| ReviewReportPosition | 72 · 75 | If Len(classifiedCode) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ReviewReportPosition | 73–74 · 76 | If NonstandardReportSection(NonstandardGroup(classifiedCode)) = 2 Then AddExportIssue "Нестандартные элементы исключены из АКЗ", location | Операция реализации — см. условие и назначение процедуры |
| ReviewStampRows | 81 · 84 | For rowNo = 6 To 11 | Операция реализации — см. условие и назначение процедуры |
| ReviewStampRows | 82 · 85 | missed = "": filled = 0 | Операция реализации — см. условие и назначение процедуры |
| ReviewStampRows | 84 · 87 | If Len(Trim$(CStr(stampSheet.Cells(rowNo, stampColumn).Value2))) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| ReviewStampRows | 85 · 88 | If Len(missed) &gt; 0 Then missed = missed & ", " | Операция реализации — см. условие и назначение процедуры |
| ReviewStampRows | 88 · 91 | filled = filled + 1 | Операция реализации — см. условие и назначение процедуры |
| ReviewStampRows | 91–92 · 94 | If filled &gt; 0 And filled &lt; 3 Then AddExportIssue "Частично заполненные строки штампа", "Строка " & rowNo & ": " & missed | Операция реализации — см. условие и назначение процедуры |
| ShowExportResult | 98 · 101 | outputText = "Документ сохранён:" & vbCrLf & savedPath | Операция реализации — см. условие и назначение процедуры |
| ShowExportResult | 105 · 108 | outputText = outputText & vbCrLf & "  " & detailText | Операция реализации — см. условие и назначение процедуры |
| ShowExportResult | 114 · 117 | MsgBox outputText, vbInformation, "Результат выпуска" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modExportText

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| PrepareExportText | 8 · 11 | mNormPattern = "" | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 9 · 12 | n = SprRows("tNormDocs") | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 10 · 13 | If n = 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 11 · 14 | ReDim prefixes(1 To n) | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 14 · 17 | If Len(prefixText) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 16 · 19 | Do While j &gt; 1 | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 17 · 20 | If Len(prefixText) &lt;= Len(prefixes(j - 1)) Then Exit Do | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 18 · 21 | prefixes(j) = prefixes(j - 1) | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 19 · 22 | j = j - 1 | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 25 · 28 | If Len(prefixes(i)) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 26 · 29 | If Len(alternates) &gt; 0 Then alternates = alternates & "&#124;" | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 27 · 30 | alternates = alternates & Replace(EscapeExportPattern(prefixes(i)), " ", "[ " & ChrW(160) & "]+") | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 31 · 34 | letters = "A-Za-zА-Яа-яЁё" | Операция реализации — см. условие и назначение процедуры |
| PrepareExportText | 32–35 · 35 | mNormPattern = "(^&#124;[^" & letters & "0-9])((?:" & alternates & ")[ " & ChrW(160) & "]+" & "[" & letters & "]{0,4}[0-9]+[" & letters & "0-9]*" & "(?:[./:-][" & letters & "0-9]*[0-9][" & letters & "0-9]*)*)" & "(?![" & letters & "0-9]&#124;[./:-][0-9" & letters & "])" | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 43 · 46 | nb = ChrW(160) | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 44 · 47 | letters = "A-Za-zА-Яа-яЁё" | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 45 · 48 | edge = "(?![" & letters & "0-9])" | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 46 · 49 | Set rx = CreateObject("VBScript.RegExp") | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 49 · 52 | If Len(mNormPattern) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 52 · 55 | For i = matches.count - 1 To 0 Step -1 | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 54 · 57 | startAt = hiT.FirstIndex + Len(hiT.SubMatches(0)) | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 55 · 58 | piece = hiT.SubMatches(1) | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 56–57 · 59 | FormatExportText = Left$(FormatExportText, startAt) & Replace(Replace(piece, " ", nb), "-", ChrW(8209)) & Mid$(FormatExportText, startAt + Len(piece) + 1) | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 60 · 63 | rx.Pattern = "(^&#124;[^" & letters & "0-9])(DN&#124;PN)[ " & nb & "]*([0-9]+(?:[.,][0-9]+)?)" & edge | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 61 · 64 | FormatExportText = rx.Replace(FormatExportText, "$1$2" & nb & "$3") | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 62 · 65 | rx.Pattern = "([0-9])[ ]+(°[СC]&#124;МПа&#124;кПа&#124;Па&#124;мм&#124;см&#124;км&#124;м[" & ChrW(178) & ChrW(179) & "23]?&#124;кг&#124;г&#124;т&#124;шт\.?&#124;бар&#124;л&#124;%)" & edge | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 63 · 66 | FormatExportText = rx.Replace(FormatExportText, "$1" & nb & "$2") | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 64–65 · 67 | rx.Pattern = "(^&#124;[^" & letters & "0-9])(сталь&#124;стали&#124;тип&#124;типа&#124;исполнение)[ ]+(" & "(?=[" & letters & "0-9-]*[0-9])[A-Za-zА-Яа-яЁё0-9]+(?:-[A-Za-zА-Яа-яЁё0-9]+)*&#124;[EFBЕВ])" & edge | Операция реализации — см. условие и назначение процедуры |
| FormatExportText | 66 · 69 | FormatExportText = rx.Replace(FormatExportText, "$1$2" & nb & "$3") | Операция реализации — см. условие и назначение процедуры |
| EscapeExportPattern | 71 · 74 | For i = 1 To Len(phrase) | Операция реализации — см. условие и назначение процедуры |
| EscapeExportPattern | 72 · 75 | regexChar = Mid$(phrase, i, 1) | Операция реализации — см. условие и назначение процедуры |
| EscapeExportPattern | 73 · 76 | If InStr("\.^$&#124;?*+()[]{}", regexChar) &gt; 0 Then EscapeExportPattern = EscapeExportPattern & "\" | Операция реализации — см. условие и назначение процедуры |

### modLayout

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 3 · 6 | Public Const sh As String = "Сводная" | Именованная константа реализации или контракта модуля |
| Объявления | 4 · 7 | Public Const MARKCOL As Long = 27 | Именованная константа реализации или контракта модуля |
| Объявления | 5 · 8 | Public Const SVC_FIRST As Long = 28 | Именованная константа реализации или контракта модуля |
| Объявления | 6 · 9 | Public Const POS_ROWS As Long = 3 | Именованная константа реализации или контракта модуля |
| Объявления | 7 · 10 | Public Const VALVE_CANONICAL_COL As Long = 58 | Именованная константа реализации или контракта модуля |
| Объявления | 8 · 11 | Public Const WORK_COMMENT_COL As Long = 12 | Именованная константа реализации или контракта модуля |
| Объявления | 9 · 12 | Public Const NOTE_SIZING_COL As Long = 57 | Именованная константа реализации или контракта модуля |
| Объявления | 11 · 14 | Public Const VAC_STRENGTH_DENSITY As Double = 0.2 | Именованная константа реализации или контракта модуля |
| Объявления | 12 · 15 | Public Const VAC_TIGHTNESS As Double = 0.1 | Именованная константа реализации или контракта модуля |
| Объявления | 13 · 16 | Public Const COL_SERVICE_LIFE As Long = 10 | Именованная константа реализации или контракта модуля |
| Объявления | 15 · 18 | Public Const SEC_LAST As Long = 22 | Именованная константа реализации или контракта модуля |
| Объявления | 16 · 19 | Public Const JNT_FIRST As Long = 11 | Именованная константа реализации или контракта модуля |
| Объявления | 17 · 20 | Public Const JNT_MAX As Long = 6 | Именованная константа реализации или контракта модуля |
| Объявления | 18 · 21 | Public Const COL_HEIGHT As Long = 9 | Именованная константа реализации или контракта модуля |
| Объявления | 19 · 22 | Public Const HEIGHT_LIST As String = "Подземная,До 5 м,выше 5 м до 10 м,выше 10 м до 15 м,выше 15 м до 20 м,выше 20 м до 25 м,выше 25 м до 30 м,выше 30 м" | Именованная константа реализации или контракта модуля |
| Объявления | 20 · 23 | Public Const HEIGHT_DEFAULT As String = "До 5 м" | Именованная константа реализации или контракта модуля |
| Объявления | 21 · 24 | Public Const GOST_CLASS_LIST As String = "А(а),А(б),Б(а),Б(б),Б(в),В" | Именованная константа реализации или контракта модуля |
| Объявления | 22 · 25 | Public Const TRTS_CLASS_LIST As String = "1,2" | Именованная константа реализации или контракта модуля |
| Объявления | 23 · 26 | Public Const STATE_LIST As String = "Г,Ж,Гж,вакуум" | Именованная константа реализации или контракта модуля |
| Объявления | 24 · 27 | Public Const INS_LIST As String = "без изоляции,в изоляции,в изоляции с электрообогревом,в изоляции с парообогревом" | Именованная константа реализации или контракта модуля |
| Объявления | 25 · 28 | Public Const TEST_MED_LIST As String = "гидр.,пневм.,(не проводить)" | Именованная константа реализации или контракта модуля |
| Объявления | 26 · 29 | Public Const TIGHT_MED_LIST As String = "пневм.,(не проводить)" | Именованная константа реализации или контракта модуля |
| LastUsedRow | 46–47 · 49 | Set f = ShSv().Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious) | Адресация, оформление или управление состоянием рабочего листа |
| FirstHdr | 53 · 56 | For r = 1 To LastUsedRow() | Адресация, оформление или управление состоянием рабочего листа |
| FirstHdr | 54 · 57 | If CStr(ShSv().Cells(r, MARKCOL).value) = "HDR" Then FirstHdr = r: Exit Function | Адресация, оформление или управление состоянием рабочего листа |
| col | 65 · 68 | Set mCols = CreateObject("Scripting.Dictionary") | Адресация, оформление или управление состоянием рабочего листа |
| col | 67 · 70 | If h = 0 Then Err.Raise vbObjectError + 20, , "На листе нет ни одного блока." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| col | 68 · 71 | For i = 1 To 60 | Адресация, оформление или управление состоянием рабочего листа |
| col | 71 · 74 | If Len(s) &gt; 0 Then mCols(s) = i | Адресация, оформление или управление состоянием рабочего листа |
| col | 75 · 78 | If nm = "Высота монтажа" And Not mCols.Exists(nm) Then | Адресация, оформление или управление состоянием рабочего листа |
| col | 76 · 79 | If mCols.Exists("Высота демонтажа") Then | Адресация, оформление или управление состоянием рабочего листа |
| col | 81 · 84 | If Not mCols.Exists(nm) Then Err.Raise vbObjectError + 21, , "Не найдена колонка «" & nm & "». Запустите ОбновитьСлужебныеЗаголовки." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| HdrOf | 87 · 90 | For i = 1 To r | Адресация, оформление или управление состоянием рабочего листа |
| HdrOf | 89 · 92 | If m = "SEC" Then sec = i | Адресация, оформление или управление состоянием рабочего листа |
| HdrOf | 90 · 93 | If m = "HDR" Then hdr = i | Адресация, оформление или управление состоянием рабочего листа |
| SecOfHdr | 97 · 100 | For i = 1 To h | Адресация, оформление или управление состоянием рабочего листа |
| SecOfHdr | 98 · 101 | If CStr(ShSv().Cells(i, MARKCOL).value) = "SEC" Then s = i | Адресация, оформление или управление состоянием рабочего листа |
| SecOfRow | 105 · 108 | For i = 1 To r | Адресация, оформление или управление состоянием рабочего листа |
| SecOfRow | 107 · 110 | If m = "SEC" Then s = i | Адресация, оформление или управление состоянием рабочего листа |
| SecOfRow | 108 · 111 | If m = "HDR" Then h = i | Адресация, оформление или управление состоянием рабочего листа |
| SecOfRow | 110 · 113 | If s &gt; 0 And h &lt; s Then SecOfRow = s Else SecOfRow = 0 | Адресация, оформление или управление состоянием рабочего листа |
| BlockEnd | 116 · 119 | If last &lt; h + 1 Then last = h + 1 | Адресация, оформление или управление состоянием рабочего листа |
| BlockEnd | 117 · 120 | For r = h + 1 To last + 1 | Адресация, оформление или управление состоянием рабочего листа |
| BlockEnd | 119 · 122 | If m = "SEC" Or m = "GAP" Then BlockEnd = r - 1: Exit Function | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСлужебныеЗаголовки | 130 · 133 | For r = 1 To LastUsedRow() | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСлужебныеЗаголовки | 131 · 134 | If CStr(ws.Cells(r, MARKCOL).value) = "HDR" Then | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСлужебныеЗаголовки | 136 · 139 | n = n + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСлужебныеЗаголовки | 141 · 144 | MsgBox "Блоков обработано: " & n, vbInformation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДиагностикаКолонок | 148 · 151 | If h = 0 Then MsgBox "Нет блоков.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДиагностикаКолонок | 149 · 152 | Set d = CreateObject("Scripting.Dictionary") | Адресация, оформление или управление состоянием рабочего листа |
| ДиагностикаКолонок | 150 · 153 | For i = 1 To 60 | Адресация, оформление или управление состоянием рабочего листа |
| ДиагностикаКолонок | 152 · 155 | If Len(s) &gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ДиагностикаКолонок | 154 · 157 | dup = dup & "«" & s & "» -&gt; колонки " & d(s) & " и " & i & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ДиагностикаКолонок | 160 · 163 | msg = "HDR = строка " & h & vbCrLf & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ДиагностикаКолонок | 161 · 164 | If Len(dup) &gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ДиагностикаКолонок | 162 · 165 | msg = msg & "ДУБЛИ ЗАГОЛОВКОВ:" & vbCrLf & dup & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ДиагностикаКолонок | 164 · 167 | msg = msg & "Дублей заголовков нет." & vbCrLf & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ДиагностикаКолонок | 170 · 173 | msg = msg & CStr(v) & " -&gt; " & col(CStr(v)) & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ДиагностикаКолонок | 172 · 175 | msg = msg & CStr(v) & " -&gt; НЕ НАЙДЕНА" & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ДиагностикаКолонок | 175 · 178 | MsgBox msg, vbInformation, "Колонки блока" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modLayoutFormat

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 2 · 5 | Private Const SEC_LEFT_LAST As Long = 9 | Именованная константа реализации или контракта модуля |
| Объявления | 3 · 6 | Private Const SERVICE_LIFE_TITLE As String = "Срок службы / отбраковочный размер" | Именованная константа реализации или контракта модуля |
| FormatPositionRows | 11 · 14 | If DeferPositionFormat Or firstRow &lt;= 0 Or lastRow &lt; firstRow Then Exit Sub | Адресация, оформление или управление состоянием рабочего листа |
| FormatPositionRows | 13 · 16 | Set positionCells = ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, VIS_LAST)) | Адресация, оформление или управление состоянием рабочего листа |
| FormatPositionRows | 21 · 24 | ws.Range(ws.Cells(firstRow, 2), ws.Cells(lastRow, 2)).HorizontalAlignment = xlLeft | Адресация, оформление или управление состоянием рабочего листа |
| FormatPositionRows | 22 · 25 | Union(positionCells.Columns(1), positionCells.Columns(4).Resize(, 3), positionCells.Columns(9)).WrapText = False | Адресация, оформление или управление состоянием рабочего листа |
| FormatPositionRows | 23–24 · 26 | Union(positionCells.Columns(2).Resize(, 2), positionCells.Columns(7).Resize(, 2), positionCells.Columns(10)).WrapText = True | Адресация, оформление или управление состоянием рабочего листа |
| FormatPositionRows | 35 · 38 | If errorCode &lt;&gt; 0 Then Err.Raise errorCode, , formatFailure | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MatchNoteWidth | 45 · 48 | If sizingColumn.Width &lt;= pointWidth And pointWidth - sizingColumn.Width &lt; 0.75 Then Exit Sub | Адресация, оформление или управление состоянием рабочего листа |
| MatchNoteWidth | 46 · 49 | high = 255 | Адресация, оформление или управление состоянием рабочего листа |
| MatchNoteWidth | 47 · 50 | For i = 1 To 12 | Адресация, оформление или управление состоянием рабочего листа |
| MatchNoteWidth | 48 · 51 | trial = (low + high) / 2 | Адресация, оформление или управление состоянием рабочего листа |
| MatchNoteWidth | 54 · 57 | If pointWidth - sizingColumn.Width &lt; 0.75 Then Exit Sub | Адресация, оформление или управление состоянием рабочего листа |
| SetBlockBorders | 62 · 65 | Public Sub SetBlockBorders(ByVal s As Long, Optional ByVal forceLast As Long = 0) | Значение необязательного аргумента — контракт существующих вызовов |
| SetBlockBorders | 65 · 68 | g = s - 1 | Адресация, оформление или управление состоянием рабочего листа |
| SetBlockBorders | 66 · 69 | h = s + 4 | Адресация, оформление или управление состоянием рабочего листа |
| SetBlockBorders | 72 · 75 | If g &gt;= 1 Then | Адресация, оформление или управление состоянием рабочего листа |
| SetBlockBorders | 73 · 76 | With ws.Range(ws.Cells(g, 1), ws.Cells(g, SEC_LAST)) | Адресация, оформление или управление состоянием рабочего листа |
| SetBlockBorders | 80 · 83 | With ws.Range(ws.Cells(s, 1), ws.Cells(s + 3, SEC_LEFT_LAST)) | Адресация, оформление или управление состоянием рабочего листа |
| SetBlockBorders | 85 · 88 | With ws.Range(ws.Cells(h, 1), ws.Cells(lastR, VIS_LAST)) | Адресация, оформление или управление состоянием рабочего листа |
| SetBlockBorders | 94 · 97 | With ws.Range(ws.Cells(s, v), ws.Cells(s + 3, v)).Borders(xlEdgeRight) | Адресация, оформление или управление состоянием рабочего листа |
| SetBlockBorders | 101–102 · 104 | ws.Range(ws.Cells(s, 1), ws.Cells(s + 3, SEC_LEFT_LAST)).BorderAround LineStyle:=xlContinuous, Weight:=xlMedium | Адресация, оформление или управление состоянием рабочего листа |
| SetBlockBorders | 104 · 107 | If CStr(ws.Cells(lastR + 1, MARKCOL).value) = "GAP" Then | Адресация, оформление или управление состоянием рабочего листа |
| SetBlockBorders | 105 · 108 | With ws.Range(ws.Cells(lastR + 1, 1), ws.Cells(lastR + 1, SEC_LAST)) | Адресация, оформление или управление состоянием рабочего листа |
| FormatServiceLifeCells | 117 · 120 | .Interior.Color = RGB(217, 217, 217) | Адресация, оформление или управление состоянием рабочего листа |
| FormatServiceLifeCells | 125 · 128 | With ws.Range(ws.Cells(h + 1, COL_SERVICE_LIFE), ws.Cells(lastR, COL_SERVICE_LIFE)) | Адресация, оформление или управление состоянием рабочего листа |
| FormatServiceLifeCells | 126 · 129 | .NumberFormat = "@" | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьГрафуСрокаСлужбы | 137 · 140 | For h = 1 To lastR | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьГрафуСрокаСлужбы | 138 · 141 | If ws.Cells(h, MARKCOL).Value2 = "HDR" Then | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 156 · 159 | grey = RGB(217, 217, 217) | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 157 · 160 | green = RGB(146, 208, 80) | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 158 · 161 | yellow = RGB(255, 255, 0) | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 159 · 162 | blue = RGB(157, 197, 253) | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 173 · 176 | ws.Range(ws.Cells(s + 1, 1), ws.Cells(s + 3, 1)).Interior.Color = grey | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 174 · 177 | ws.Range(ws.Cells(s, 3), ws.Cells(s + 3, 3)).Interior.Color = grey | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 175 · 178 | ws.Range(ws.Cells(s, 5), ws.Cells(s + 1, 7)).Interior.Color = grey | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 176 · 179 | ws.Range(ws.Cells(s, 8), ws.Cells(s + 2, 8)).Interior.Color = grey | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 179 · 182 | ws.Cells(s, 1).Interior.Color = green | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 180 · 183 | ws.Range(ws.Cells(s, 2), ws.Cells(s + 2, 2)).Interior.Color = green | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 181 · 184 | ws.Range(ws.Cells(s, 4), ws.Cells(s + 3, 4)).Interior.Color = green | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 184 · 187 | ws.Cells(s + 3, 2).Interior.Color = yellow | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 185 · 188 | ws.Range(ws.Cells(s + 2, 5), ws.Cells(s + 2, 6)).Interior.Color = yellow | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 186 · 189 | ws.Cells(s + 2, 7).Interior.Color = yellow | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 187 · 190 | ws.Cells(s, 9).Interior.Color = yellow | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 188 · 191 | ws.Range(ws.Cells(s + 3, 8), ws.Cells(s + 3, 9)).Interior.Color = yellow | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 191 · 194 | ws.Range(ws.Cells(s + 3, 5), ws.Cells(s + 3, 7)).Interior.Color = blue | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 192 · 195 | ws.Cells(s + 1, 9).Interior.Color = blue | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 193 · 196 | ws.Cells(s + 2, 9).Interior.Color = blue | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 195 · 198 | ws.Cells(s + 1, 9).NumberFormat = "@" | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 196 · 199 | ws.Cells(s + 2, 9).NumberFormat = "@" | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 198 · 201 | With ws.Range(ws.Cells(s, 1), ws.Cells(s + 3, SEC_LEFT_LAST)) | Адресация, оформление или управление состоянием рабочего листа |
| ApplyBlockFormat | 203 · 206 | ФорматМатрицыСтыков s, 0 | Адресация, оформление или управление состоянием рабочего листа |
| FormatSectionText | 219 · 222 | With Union(ws.Cells(s, 1), ws.Range(ws.Cells(s, 2), ws.Cells(s + 2, 2))) | Адресация, оформление или управление состоянием рабочего листа |
| FormatSectionText | 220 · 223 | If .NumberFormat &lt;&gt; "@" Or IsNull(.NumberFormat) Then .NumberFormat = "@" | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 231 · 234 | Dim originalWidths(0 To 9) As Double, originalHidden(0 To 9) As Boolean | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 234–235 · 237 | Set lastSetting = Лист3.Cells.Find(What:="*", After:=Лист3.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, SearchFormat:=False) | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 236 · 239 | firstSizingRow = 1 | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 237 · 240 | If Not lastSetting Is Nothing Then firstSizingRow = lastSetting.row + 1 | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 238 · 241 | Set sizing = Лист3.Cells(firstSizingRow, NOTE_SIZING_COL).Resize(lastRow - firstRow + 1, 10) | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 240 · 243 | sizing.NumberFormat = "@" | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 242 · 245 | Set sizingColumn = sizing.Columns(i + 1).EntireColumn | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 245 · 248 | prepared = i + 1 | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 249 · 252 | If measureArea.Columns.count = 1 Then | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 258 · 261 | Set sizingCell = sizing.Cells(r - firstRow + 1, i + 1) | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 274 · 277 | ws.Rows(r).RowHeight = Application.Max(15, sizing.Rows(r - firstRow + 1).RowHeight) | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 280 · 283 | For i = 0 To prepared - 1 | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 281 · 284 | Set sizingColumn = sizing.Columns(i + 1).EntireColumn | Адресация, оформление или управление состоянием рабочего листа |
| FitPositionText | 286 · 289 | If failure &lt;&gt; 0 Then Err.Raise failure, , failureText | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FormatWorkCommentCells | 296 · 299 | Set commentCells = ws.Cells(r, WORK_COMMENT_COL).Resize(, 4) | Адресация, оформление или управление состоянием рабочего листа |
| FormatWorkCommentCells | 297 · 300 | alreadyMerged = (commentCells.Cells(1, 1).MergeArea.Address = commentCells.Address) | Адресация, оформление или управление состоянием рабочего листа |
| FormatWorkCommentCells | 302 · 305 | If Application.CountA(commentCells.Cells(1, 2).Resize(, 3)) &gt; 0 Then GoTo nextRow | Адресация, оформление или управление состоянием рабочего листа |
| FormatWorkCommentCells | 306 · 309 | .Font.Size = 11 | Адресация, оформление или управление состоянием рабочего листа |
| FormatWorkCommentCells | 310 · 313 | .NumberFormat = "@" | Адресация, оформление или управление состоянием рабочего листа |
| FormatWorkCommentCells | 317 · 320 | If ws.Cells(r, MARKCOL).Value2 = "HDR" Then | Адресация, оформление или управление состоянием рабочего листа |
| FormatWorkCommentCells | 318 · 321 | If IsEmpty(commentCells.Cells(1, 1).Value2) Then commentCells.Cells(1, 1).Value2 = "Рабочие комментарии" | Адресация, оформление или управление состоянием рабочего листа |
| FormatWorkCommentCells | 321 · 324 | commentCells.Interior.Color = RGB(217, 217, 217) | Адресация, оформление или управление состоянием рабочего листа |
| InitializeWorkComments | 333 · 336 | For r = 1 To LastUsedRow() | Адресация, оформление или управление состоянием рабочего листа |
| InitializeWorkComments | 334 · 337 | If CStr(ws.Cells(r, MARKCOL).Value2) = "HDR" Then | Адресация, оформление или управление состоянием рабочего листа |
| InitializeWorkComments | 337 · 340 | FormatPositionRows r + 1, blockLast | Адресация, оформление или управление состоянием рабочего листа |

### modLayoutHighlight

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| DupColor | 8 · 11 | DupColor = RGB(255, 199, 206) | Адресация, оформление или управление состоянием рабочего листа |
| OutPendingColor | 12 · 15 | OutPendingColor = RGB(255, 192, 0) | Адресация, оформление или управление состоянием рабочего листа |
| OutSentColor | 16 · 19 | OutSentColor = RGB(226, 239, 218) | Адресация, оформление или управление состоянием рабочего листа |
| NormDupText | 21 · 24 | t = Replace(s, vbLf, " ") | Адресация, оформление или управление состоянием рабочего листа |
| NormDupText | 22 · 25 | t = Replace(t, vbCr, " ") | Адресация, оформление или управление состоянием рабочего листа |
| NormDupText | 23 · 26 | t = Replace(t, Chr$(160), " ") | Адресация, оформление или управление состоянием рабочего листа |
| NormDupText | 25 · 28 | Do While InStr(t, "  ") &gt; 0 | Адресация, оформление или управление состоянием рабочего листа |
| NormDupText | 26 · 29 | t = Replace(t, "  ", " ") | Адресация, оформление или управление состоянием рабочего листа |
| ColArray | 47 · 50 | ReDim one(1 To 1, 1 To 1) | Адресация, оформление или управление состоянием рабочего листа |
| ColArray | 48 · 51 | one(1, 1) = ws.Cells(r1, c).value | Адресация, оформление или управление состоянием рабочего листа |
| СостояниеВнеБазы | 61 · 64 | nm = Trim$(CStr(ws.Cells(r, col("Наименование")).value)) | Адресация, оформление или управление состоянием рабочего листа |
| СостояниеВнеБазы | 63 · 66 | typ = Trim$(CStr(ws.Cells(r, col("Тип")).value)) | Адресация, оформление или управление состоянием рабочего листа |
| СостояниеВнеБазы | 64 · 67 | stt = UCase$(Trim$(CStr(ws.Cells(r, col("Статус")).value))) | Адресация, оформление или управление состоянием рабочего листа |
| СостояниеВнеБазы | 66 · 69 | If stt = "НЕСТАНДАРТ ОТПРАВЛЕН" Then | Адресация, оформление или управление состоянием рабочего листа |
| СостояниеВнеБазы | 67 · 70 | СостояниеВнеБазы = "SENT" | Адресация, оформление или управление состоянием рабочего листа |
| СостояниеВнеБазы | 69 · 72 | СостояниеВнеБазы = "NEW" | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 92 · 95 | If h = 0 Then Exit Sub | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 94 · 97 | If CStr(ws.Cells(h, MARKCOL).value) &lt;&gt; "HDR" Then Exit Sub | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 97 · 100 | For i = h + 1 To e | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 99 · 102 | If mk = "SEC" Or mk = "GAP" Or mk = "HDR" Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 100 · 103 | e = i - 1 | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 105 · 108 | If n &lt; 1 Then Exit Sub | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 107 · 110 | cB = col("Наименование") | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 108 · 111 | cQ = ColSafe("Опросной лист") | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 109 · 112 | If cQ = 0 Then cQ = ColSafe("Опросный лист") | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 110 · 113 | cU = col("Ед.изм.") | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 111 · 114 | cm = col("Масса 1 ед") | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 112 · 115 | cN = col("Примечание") | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 113 · 116 | cT = col("Тип") | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 114 · 117 | cS = col("Статус") | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 115 · 118 | cH = ColSafe("Высота монтажа") | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 126 · 129 | ReDim kArr(1 To n) | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 127 · 130 | ReDim outb(1 To n) | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 128 · 131 | ReDim sent(1 To n) | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 129 · 132 | ReDim quizMissing(1 To n) | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 130 · 133 | Set cnt = CreateObject("Scripting.Dictionary") | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 134 · 137 | nm = CStr(aName(i, 1)) | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 135 · 138 | If Len(nm) &gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 136 · 139 | If cQ &gt; 0 Then qz = CStr(aQuiz(i, 1)) Else qz = "" | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 137 · 140 | If cH &gt; 0 Then hVal = UCase$(Trim$(CStr(aHeight(i, 1)))) Else hVal = "" | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 141–143 · 144 | k = DupKeyExport(ValveTypography(CanonicalPositionCaption(ws, h + i, nm), CStr(aType(i, 1))), qz, CStr(aUnit(i, 1)), CStr(aMass(i, 1)), CStr(aNote(i, 1))) & Chr$(2) & hVal | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 144 · 147 | quizMissing(i) = ValveDrivePowered(ValvePositionDrive(ws, h + i)) And Len(Trim$(qz)) = 0 | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 147 · 150 | cnt(k) = cnt(k) + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 149 · 152 | cnt.Add k, 1 | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 152 · 155 | typ = Trim$(CStr(aType(i, 1))) | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 153 · 156 | stt = UCase$(Trim$(CStr(aStat(i, 1)))) | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 164 · 167 | nm = Trim$(CStr(aName(i, 1))) | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 165 · 168 | sent(i) = (CStr(aStat(i, 1)) = "НЕСТАНДАРТ ОТПРАВЛЕН") | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 166 · 169 | nOut = nOut + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 173 · 176 | wantRow = 0 | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 174 · 177 | If Len(kArr(i)) &gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 175 · 178 | If cnt(kArr(i)) &gt; 1 Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 177 · 180 | nRows = nRows + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 181 · 184 | If wantRow &gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 182 · 185 | If ws.Cells(r, 2).Interior.Color &lt;&gt; wantRow Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 183 · 186 | ws.Range(ws.Cells(r, 2), ws.Cells(r, VIS_LAST)).Interior.Color = wantRow | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 186 · 189 | If ws.Cells(r, 2).Interior.Pattern &lt;&gt; xlNone Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 187 · 190 | ws.Range(ws.Cells(r, 2), ws.Cells(r, VIS_LAST)).Interior.Pattern = xlNone | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 191 · 194 | If cQ &gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 194 · 197 | .Color = RGB(221, 235, 247) | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 195 · 198 | ElseIf .Color = RGB(221, 235, 247) Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 196 · 199 | If wantRow &gt; 0 Then .Color = wantRow Else .Pattern = xlNone | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 210 · 213 | If wantA &gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 211 · 214 | If ws.Cells(r, 1).Interior.Color &lt;&gt; wantA Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 212 · 215 | ws.Cells(r, 1).Interior.Color = wantA | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 215 · 218 | If ws.Cells(r, 1).Interior.Pattern &lt;&gt; xlNone Then | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 216 · 219 | ws.Cells(r, 1).Interior.Pattern = xlNone | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 222 · 225 | If cnt(v) &gt; 1 Then nGrp = nGrp + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 226 · 229 | msg = "Блок HDR=" & h & ", строки " & (h + 1) & "-" & e & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 227 · 230 | msg = msg & "Правило: все поля кроме количества + отметка монтажа" & vbCrLf & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 228 · 231 | msg = msg & "Групп дублей: " & nGrp & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 229 · 232 | msg = msg & "Строк-дублей: " & nRows & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ПодсветитьДублиУчастка | 230 · 233 | msg = msg & "Позиций вне базы: " & nOut | Адресация, оформление или управление состоянием рабочего листа |
| ColSafe | 238 · 241 | If Err.Number &lt;&gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ColSafe | 240 · 243 | ColSafe = 0 | Адресация, оформление или управление состоянием рабочего листа |
| DupKeyExport | 250 · 253 | DupKeyExport = nm & Chr$(1) & qz & Chr$(1) & un & Chr$(1) & m1 & Chr$(1) & nt | Адресация, оформление или управление состоянием рабочего листа |
| СнятьПодсветкуДублей | 264 · 267 | For r = 1 To last | Адресация, оформление или управление состоянием рабочего листа |
| СнятьПодсветкуДублей | 265 · 268 | If IsOurFill(ws.Cells(r, 1)) Or IsOurFill(ws.Cells(r, 2)) Then | Адресация, оформление или управление состоянием рабочего листа |
| СнятьПодсветкуДублей | 266 · 269 | ws.Range(ws.Cells(r, 1), ws.Cells(r, VIS_LAST)).Interior.Pattern = xlNone | Адресация, оформление или управление состоянием рабочего листа |
| СнятьПодсветкуДублей | 267 · 270 | n = n + 1 | Адресация, оформление или управление состоянием рабочего листа |
| СнятьПодсветкуДублей | 272 · 275 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| PaintDataMissing | 279 · 282 | v = ShSv().Cells(r, col("Угол")).value | Адресация, оформление или управление состоянием рабочего листа |
| PaintDataMissing | 285 · 288 | v = ShSv().Cells(r, col("Длина")).value | Адресация, оформление или управление состоянием рабочего листа |

### modLayoutPositions

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ПеренумероватьБлок | 5 · 8 | Public Sub ПеренумероватьБлок(ByVal h As Long, Optional ByVal changedRow As Long = 0) | Значение необязательного аргумента — контракт существующих вызовов |
| ПеренумероватьБлок | 7 · 10 | cB = col("Наименование"): cA = col("№") | Адресация, оформление или управление состоянием рабочего листа |
| ПеренумероватьБлок | 8 · 11 | n = 0 | Адресация, оформление или управление состоянием рабочего листа |
| ПеренумероватьБлок | 9 · 12 | For r = h + 1 To BlockEnd(h) | Адресация, оформление или управление состоянием рабочего листа |
| ПеренумероватьБлок | 10 · 13 | If Len(Trim$(CStr(ShSv().Cells(r, cB).value))) &gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ПеренумероватьБлок | 11 · 14 | n = n + 1 | Адресация, оформление или управление состоянием рабочего листа |
| NextInputNo | 31 · 34 | k = col("№ввода"): last = LastUsedRow() | Адресация, оформление или управление состоянием рабочего листа |
| NextInputNo | 32 · 35 | If last = 0 Then NextInputNo = 1: Exit Function | Адресация, оформление или управление состоянием рабочего листа |
| NextInputNo | 33 · 36 | For Each c In ShSv().Range(ShSv().Cells(1, k), ShSv().Cells(last, k)) | Адресация, оформление или управление состоянием рабочего листа |
| NextInputNo | 38 · 41 | NextInputNo = CLng(mx) + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьПозицию | 47 · 50 | If CStr(ShSv().Cells(ActiveCell.row, MARKCOL).value) = "GAP" Then | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьПозицию | 48 · 51 | Err.Raise vbObjectError + 41, , "Курсор на служебной строке-разделителе." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДобавитьПозицию | 51 · 54 | If h = 0 Then Err.Raise vbObjectError + 40, , "Курсор не внутри блока позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДобавитьПозицию | 53 · 56 | ins = e + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьПозицию | 55 · 58 | With ShSv().Range(ShSv().Cells(ins, 1), ShSv().Cells(ins, 40)) | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьПозицию | 58 · 61 | .RowHeight = 15 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьПозицию | 63 · 66 | ShSv().Range(ShSv().Cells(ins, 7), ShSv().Cells(ins, 8)).Merge | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьПозицию | 68 · 71 | ShSv().Cells(ins, col("Наименование")).Select | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьПозицию | 71 · 74 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ВставитьСтрокуПозиции | 74–75 · 77 | Public Sub ВставитьСтрокуПозиции(ByVal r As Long, Optional ByVal above As Boolean = False, Optional ByVal cnt As Long = 1) | Значение необязательного аргумента — контракт существующих вызовов |
| ВставитьСтрокуПозиции | 82 · 85 | If h = 0 Then Err.Raise vbObjectError + 40, , "Курсор не внутри блока позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ВставитьСтрокуПозиции | 83 · 86 | If cnt &lt; 1 Then cnt = 1 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 84 · 87 | If cnt &gt; 100 Then cnt = 100 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 85 · 88 | If above Then ins = r Else ins = r + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 86 · 89 | ShSv().Rows(ins & ":" & ins + cnt - 1).Insert Shift:=xlDown | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 87 · 90 | With ShSv().Range(ShSv().Cells(ins, 1), ShSv().Cells(ins + cnt - 1, 40)) | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 90 · 93 | .RowHeight = 15 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 95 · 98 | .NumberFormat = "General" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 98 · 101 | For i = ins To ins + cnt - 1 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 99 · 102 | ShSv().Range(ShSv().Cells(i, 7), ShSv().Cells(i, 8)).Merge | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 105 · 108 | If s &gt; 0 Then SetBlockBorders s, ins + cnt - 1 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 107 · 110 | FormatPositionRows ins, ins + cnt - 1 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 108 · 111 | ShSv().Cells(ins, col("Наименование")).Select | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьСтрокуПозиции | 111 · 114 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ОчиститьПозицию | 121 · 124 | If h = 0 Then Err.Raise vbObjectError + 40, , "Курсор не внутри блока позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ОчиститьПозицию | 126 · 129 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| УдалитьСтрокуПозиции | 136 · 139 | If h = 0 Then Err.Raise vbObjectError + 40, , "Курсор не внутри блока позиций." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| УдалитьСтрокуПозиции | 137–138 · 140 | If MsgBox("Удалить строку позиции " & r & "? Нумерация блока будет пересчитана.", vbQuestion + vbYesNo, "Удаление строки") &lt;&gt; vbYes Then GoTo fin | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| УдалитьСтрокуПозиции | 142 · 145 | If s &gt; 0 Then SetBlockBorders s | Адресация, оформление или управление состоянием рабочего листа |
| УдалитьСтрокуПозиции | 146 · 149 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| СортироватьУчасток | 165 · 168 | If n &lt; 2 Then | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 166 · 169 | If Not silent Then MsgBox "В этом участке нечего сортировать.", vbInformation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| СортироватьУчасток | 170 · 173 | ReDim keys(1 To n) | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 171 · 174 | ReDim cur(1 To n) | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 182 · 185 | q = 0 | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 183 · 186 | For j = p + 1 To n | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 186 · 189 | If q &gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 190 · 193 | For j = q To p + 1 Step -1 | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 191 · 194 | cur(j) = cur(j - 1) | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 194 · 197 | moved = moved + 1 | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 202 · 205 | If s &gt; 0 Then SetBlockBorders s | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 203 · 206 | FormatPositionRows h + 1, h + n | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 208 · 211 | If Err.Number &lt;&gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьУчасток | 209 · 212 | MsgBox "Ошибка сортировки: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| СортироватьУчасток | 211–212 · 214 | MsgBox "Участок отсортирован." & vbCrLf & "Строк в блоке: " & n & ", перемещено: " & moved, vbInformation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| СортироватьВсеУчастки | 225 · 228 | For r = 1 To LastUsedRow() | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьВсеУчастки | 226 · 229 | If CStr(ws.Cells(r, MARKCOL).value) = "HDR" Then hs.Add r | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьВсеУчастки | 228 · 231 | If hs.count = 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьВсеУчастки | 229 · 232 | MsgBox "На листе нет участков.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| СортироватьВсеУчастки | 232–239 · 235 | If MsgBox("Отсортировать позиции ВО ВСЕХ участках?" & vbCrLf & vbCrLf & "Участков: " & hs.count & vbCrLf & "Группы: по «ПорядокГруппы» (по возрастанию)." & vbCrLf & "Внутри типа: по согласованному порядку его характеристик." & vbCrLf & "Пустые строки уйдут в конец каждого участка." & vbCrLf & vbCrLf & "Отменить через Ctrl+Z не получится — лучше сохранить книгу." & vbCrLf & "Продолжить?", vbQuestion + vbYesNo + vbDefaultButton2, "Сортировка всех участков") &lt;&gt; vbYes Then GoTo fin | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| СортироватьВсеУчастки | 243 · 246 | For i = hs.count To 1 Step -1 | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьВсеУчастки | 245 · 248 | n = n + 1 | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьВсеУчастки | 251 · 254 | If Err.Number &lt;&gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьВсеУчастки | 252 · 255 | MsgBox "Ошибка сортировки: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| СортироватьВсеУчастки | 253 · 256 | ElseIf n &gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| СортироватьВсеУчастки | 254 · 257 | MsgBox "Отсортировано участков: " & n, vbInformation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ClearPosRow | 261 · 264 | ws.Cells(r, col("Наименование")).MergeArea.ClearContents | Адресация, оформление или управление состоянием рабочего листа |
| ClearPosRow | 263 · 266 | ws.Cells(r, col("Опросной лист")).MergeArea.ClearContents | Адресация, оформление или управление состоянием рабочего листа |
| ClearPosRow | 264 · 267 | ws.Cells(r, col("Ед.изм.")).MergeArea.ClearContents | Адресация, оформление или управление состоянием рабочего листа |
| ClearPosRow | 265 · 268 | ws.Cells(r, col("Кол-во")).MergeArea.ClearContents | Адресация, оформление или управление состоянием рабочего листа |
| ClearPosRow | 266 · 269 | ws.Cells(r, col("Масса 1 ед")).MergeArea.ClearContents | Адресация, оформление или управление состоянием рабочего листа |
| ClearPosRow | 267 · 270 | ws.Cells(r, col("Примечание")).MergeArea.ClearContents | Адресация, оформление или управление состоянием рабочего листа |
| ClearPosRow | 271 · 274 | ws.Cells(r, col("№ввода")).MergeArea.ClearContents | Адресация, оформление или управление состоянием рабочего листа |
| ClearPosRow | 272 · 275 | ws.Cells(r, col("УплПов")).MergeArea.ClearContents | Адресация, оформление или управление состоянием рабочего листа |
| ClearPosRow | 273 · 276 | ws.Cells(r, col("№")).MergeArea.ClearContents | Адресация, оформление или управление состоянием рабочего листа |

### modLayoutPressure

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SectionIsVacuum | 6 · 9 | SectionIsVacuum = (StrComp(Trim$(CStr(ShSv().Cells(s, 9).Value2)), "вакуум", vbTextCompare) = 0) | Адресация, оформление или управление состоянием рабочего листа |
| SetTestFormulas | 14 · 17 | designRef = "D" & (s + 3) | Адресация, оформление или управление состоянием рабочего листа |
| SetTestFormulas | 15 · 18 | workingRef = "D" & (s + 2) | Адресация, оформление или управление состоянием рабочего листа |
| SetTestFormulas | 16 · 19 | testRef = "$E$" & (s + 2) | Адресация, оформление или управление состоянием рабочего листа |
| SetTestFormulas | 17 · 20 | tightRef = "G" & (s + 2) | Адресация, оформление или управление состоянием рабочего листа |
| SetTestFormulas | 27 · 30 | SetPressureCell ws.Cells(s + 3, 5), ws.Cells(s + 2, 5), strengthRule, resetManual | Адресация, оформление или управление состоянием рабочего листа |
| SetTestFormulas | 28 · 31 | SetPressureCell ws.Cells(s + 3, 6), ws.Cells(s + 2, 5), densityRule, resetManual | Адресация, оформление или управление состоянием рабочего листа |
| SetTestFormulas | 29 · 32 | SetPressureCell ws.Cells(s + 3, 7), ws.Cells(s + 2, 7), tightRule, resetManual | Адресация, оформление или управление состоянием рабочего листа |
| SetTestFormulas | 30 · 33 | ws.Range(ws.Cells(s + 3, 5), ws.Cells(s + 3, 7)).NumberFormat = "0.00" | Адресация, оформление или управление состоянием рабочего листа |
| TestPressureFormula | 36 · 39 | disabled = "TRIM(" & mediumRef & ")=""""" | Адресация, оформление или управление состоянием рабочего листа |
| ПересчитатьИспытания | 65 · 68 | page = "" | Адресация, оформление или управление состоянием рабочего листа |
| ПересчитатьИспытания | 70 · 73 | If Len(page) &gt; 0 Then MsgBox page, vbExclamation, WARNING_TITLE | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ПересчитатьИспытания | 73 · 76 | MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RecalculateTestPressures | 92 · 95 | designPressure = ws.Cells(r + 3, 4).Value2 | Адресация, оформление или управление состоянием рабочего листа |
| RecalculateTestPressures | 93 · 96 | missing = "" | Адресация, оформление или управление состоянием рабочего листа |
| RecalculateTestPressures | 95 · 98 | missing = "ошибка расчётного давления" | Адресация, оформление или управление состоянием рабочего листа |
| RecalculateTestPressures | 97 · 100 | missing = "нет расчётного давления" | Адресация, оформление или управление состоянием рабочего листа |
| RecalculateTestPressures | 99 · 102 | missing = "отрицательное расчётное давление" | Адресация, оформление или управление состоянием рабочего листа |
| RecalculateTestPressures | 104 · 107 | sectionName = Trim$(CStr(ws.Cells(r, 1).Value2)) | Адресация, оформление или управление состоянием рабочего листа |
| RecalculateTestPressures | 107 · 110 | summary = summary & Left$(sectionName, 70) & "стр. " & r & " — " & Left$(missing, 600) | Адресация, оформление или управление состоянием рабочего листа |
| RecalculateTestPressures | 117 · 120 | If failureNumber &lt;&gt; 0 Then Err.Raise failureNumber, "RecalculateTestPressures", failureText | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modLayoutSections

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 2 · 5 | Private Const DEMOLITION_MARK As String = "DEMOLITION" | Именованная константа реализации или контракта модуля |
| IsDemolitionSection | 7 · 10 | If s &lt; 1 Then Exit Function | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 15 · 18 | If ws.Cells(s, MARKCOL).Value2 &lt;&gt; "SEC" Then Err.Raise vbObjectError + 61, , "Не найден паспорт участка." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SetSectionDemolition | 19 · 22 | Set badge = ws.Cells(s + 3, 10) | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 20 · 23 | Set heightHeading = ws.Cells(s + 4, COL_HEIGHT) | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 21 · 24 | Set area = ws.Range(ws.Cells(s, 1), ws.Cells(s + 4, SEC_LAST)) | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 24–25 · 27 | Set shaded = Union(ws.Range(ws.Cells(s, 1), ws.Cells(s + 2, 10)), ws.Cells(s + 3, 1), ws.Range(ws.Cells(s + 3, 3), ws.Cells(s + 3, 7)), badge) | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 26–27 · 29 | Set rule = shaded.Areas(1).FormatConditions.Add(Type:=xlExpression, Formula1:="=" & markAddress & "=""" & DEMOLITION_MARK & """") | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 30 · 33 | rule.Interior.Color = RGB(235, 204, 204) | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 31 · 34 | rule.Font.Color = RGB(110, 45, 45) | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 32 · 35 | badge.Value2 = "ДЕМОНТАЖ" | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 35 · 38 | heightHeading.Value2 = "Высота демонтажа" | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 40 · 43 | For i = area.FormatConditions.count To 1 Step -1 | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 43 · 46 | If InStr(1, rule.Formula1, markAddress & "=""" & DEMOLITION_MARK & """", vbTextCompare) &gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| SetSectionDemolition | 50 · 53 | heightHeading.Value2 = "Высота монтажа" | Адресация, оформление или управление состоянием рабочего листа |
| RowIsBlank | 58 · 61 | For c = 1 To 35 | Адресация, оформление или управление состоянием рабочего листа |
| RowIsBlank | 59 · 62 | If Len(Trim$(CStr(ShSv().Cells(r, c).Formula))) &gt; 0 Then Exit Function | Адресация, оформление или управление состоянием рабочего листа |
| ПрименитьМаскуВысоты | 68 · 71 | If Len(Trim$(v)) = 0 Then Exit Sub | Адресация, оформление или управление состоянием рабочего листа |
| ПрименитьМаскуВысоты | 70 · 73 | h = s + 4 | Адресация, оформление или управление состоянием рабочего листа |
| ПрименитьМаскуВысоты | 71 · 74 | If CStr(ws.Cells(h, MARKCOL).value) &lt;&gt; "HDR" Then Exit Sub | Адресация, оформление или управление состоянием рабочего листа |
| ПрименитьМаскуВысоты | 73 · 76 | For r = h + 1 To e | Адресация, оформление или управление состоянием рабочего листа |
| НаследоватьВысоту | 83 · 86 | If s = 0 Then Exit Sub | Адресация, оформление или управление состоянием рабочего листа |
| НаследоватьВысоту | 84 · 87 | v = Trim$(CStr(ShSv().Cells(s + 3, 8).value)) | Адресация, оформление или управление состоянием рабочего листа |
| НаследоватьВысоту | 85 · 88 | If Len(v) &gt; 0 Then ShSv().Cells(r, COL_HEIGHT).value = v | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьПоляПаспортов | 101 · 104 | For s = 1 To LastUsedRow() | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьПоляПаспортов | 102 · 105 | If CStr(ws.Cells(s, MARKCOL).Value2) = "SEC" Then | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьПоляПаспортов | 104 · 107 | RefreshHeightList ws.Cells(s + 3, 8) | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьПоляПаспортов | 105 · 108 | h = s + 4 | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьПоляПаспортов | 106 · 109 | If CStr(ws.Cells(h, MARKCOL).Value2) = "HDR" Then | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьПоляПаспортов | 107 · 110 | For r = h + 1 To BlockEnd(h) | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьУчасток | 125 · 128 | For hh = 1 To LastUsedRow() + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьУчасток | 126 · 129 | If CStr(ShSv().Cells(hh, MARKCOL).value) = "HDR" Then | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьУчасток | 128 · 131 | If firstSec = 0 Then firstSec = bSec | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьУчасток | 131 · 134 | ins = bEnd + 1: found = True: Exit For | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьУчасток | 136 · 139 | If firstSec = 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьУчасток | 137 · 140 | ins = 1 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьУчасток | 139 · 142 | ins = firstSec - 1 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьУчасток | 141 · 144 | ins = lastEnd + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьУчасток | 147 · 150 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ВставитьБлок | 158 · 161 | If ins &lt; 1 Then ins = 1 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 159 · 162 | nRows = 6 + POS_ROWS | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 160 · 163 | ShSv().Rows(ins & ":" & ins + nRows - 1).Insert Shift:=xlDown | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 161 · 164 | With ShSv().Range(ShSv().Cells(ins, 1), ShSv().Cells(ins + nRows - 1, 60)) | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 165 · 168 | .RowHeight = 15 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 168 · 171 | s = ins + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 169 · 172 | h = s + 4 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 170 · 173 | rFirst = s + 5 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 171 · 174 | rLast = s + 4 + POS_ROWS | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 173 · 176 | ShSv().Cells(g, MARKCOL).value = "GAP" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 174 · 177 | ShSv().Cells(s, MARKCOL).value = "SEC" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 177 · 180 | ShSv().Cells(s + 1, 1).value = "Начало" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 178 · 181 | ShSv().Cells(s + 2, 1).value = "Конец" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 179 · 182 | ShSv().Cells(s + 3, 1).value = "Изоляция" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 182 · 185 | ShSv().Cells(s, 3).value = "Рабочая температура, °C:" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 183 · 186 | ShSv().Cells(s + 1, 3).value = "Расчетная температура, °C:" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 184 · 187 | ShSv().Cells(s + 2, 3).value = "Рабочее давление, МПа:" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 185 · 188 | ShSv().Cells(s + 3, 3).value = "Расчетное давление, МПа:" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 188 · 191 | ShSv().Range(ShSv().Cells(s, 5), ShSv().Cells(s, 7)).Merge | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 189 · 192 | ShSv().Cells(s, 5).value = "Давление испытаний, МПа:" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 190 · 193 | ShSv().Cells(s + 1, 5).value = "прочность" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 191 · 194 | ShSv().Cells(s + 1, 6).value = "плотность" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 192 · 195 | ShSv().Cells(s + 1, 7).value = "герметичность" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 193 · 196 | ShSv().Range(ShSv().Cells(s + 2, 5), ShSv().Cells(s + 2, 6)).Merge | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 196 · 199 | ShSv().Cells(s, 8).value = "Состояние среды:" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 198 · 201 | ShSv().Cells(s + 2, 8).value = "Категория по ТР ТС:" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 199 · 202 | ShSv().Range(ShSv().Cells(s + 3, 8), ShSv().Cells(s + 3, 9)).Merge | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 202 · 205 | ShSv().Cells(s, 10).value = "Сварные стыки" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 203 · 206 | ShSv().Cells(s + 1, 10).value = "Всего / Угл" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 204 · 207 | ShSv().Cells(s + 2, 10).value = "Гарант / Г.угл" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 207 · 210 | ShSv().Cells(h, MARKCOL).value = "HDR" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 208 · 211 | ShSv().Cells(h, 1).value = "№" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 209 · 212 | ShSv().Cells(h, 2).value = "Наименование" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 210 · 213 | ShSv().Cells(h, 3).value = "Опросной лист" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 211 · 214 | ShSv().Cells(h, 4).value = "Ед.изм." | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 212 · 215 | ShSv().Cells(h, 5).value = "Кол-во" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 213 · 216 | ShSv().Cells(h, 6).value = "Масса 1 ед" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 214 · 217 | ShSv().Range(ShSv().Cells(h, 7), ShSv().Cells(h, 8)).Merge | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 215 · 218 | ShSv().Cells(h, 7).value = "Примечание" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 216 · 219 | ShSv().Cells(h, 9).value = "Высота монтажа" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 224 · 227 | With ShSv().Range(ShSv().Cells(h, 1), ShSv().Cells(h, VIS_LAST)) | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 226 · 229 | .Interior.Color = RGB(217, 217, 217) | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 229 · 232 | ShSv().Range(ShSv().Cells(rFirst, 1), ShSv().Cells(rLast, VIS_LAST)).VerticalAlignment = xlCenter | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 231 · 234 | ShSv().Range(ShSv().Cells(r, 7), ShSv().Cells(r, 8)).Merge | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 237 · 240 | ShSv().Cells(s, 1).value = "Участок" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 238 · 241 | ShSv().Cells(s, 2).value = "Наименование потока" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 239 · 242 | ShSv().Cells(s + 1, 2).value = "Введите начало участка" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 240 · 243 | ShSv().Cells(s + 2, 2).value = "Введите конец участка" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 241 · 244 | ShSv().Cells(s + 3, 2).value = "без изоляции" | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 242 · 245 | ShSv().Cells(s + 3, 8).value = HEIGHT_DEFAULT | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 245 · 248 | ShSv().Columns("A").ColumnWidth = 10 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 246 · 249 | ShSv().Columns("B").ColumnWidth = 62 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 247 · 250 | ShSv().Columns("C").ColumnWidth = 32 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 248 · 251 | ShSv().Columns("D").ColumnWidth = 8 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 249 · 252 | ShSv().Columns("E").ColumnWidth = 12 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 250 · 253 | ShSv().Columns("F").ColumnWidth = 11 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 251 · 254 | ShSv().Columns("G").ColumnWidth = 14 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 252 · 255 | ShSv().Columns("H").ColumnWidth = 20 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 253 · 256 | ShSv().Columns("I").ColumnWidth = 15 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 254 · 257 | ShSv().Columns("J").ColumnWidth = 16 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 256 · 259 | ShSv().Columns(i).ColumnWidth = 7 | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 266 · 269 | ShSv().Cells(s, 1).Select | Адресация, оформление или управление состоянием рабочего листа |
| ВставитьБлок | 269 · 272 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| CleanGapRow | 273 · 276 | With ShSv().Range(ShSv().Cells(r, 1), ShSv().Cells(r, 40)) | Адресация, оформление или управление состоянием рабочего листа |
| CleanGapRow | 277 · 280 | .RowHeight = 15 | Адресация, оформление или управление состоянием рабочего листа |
| CleanGapRow | 279 · 282 | ShSv().Cells(r, MARKCOL).value = "GAP" | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 290 · 293 | For s = 1 To LastUsedRow() | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 291 · 294 | If CStr(ShSv().Cells(s, MARKCOL).value) = "SEC" Then secs.Add s | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 293 · 296 | If secs.count = 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 294 · 297 | MsgBox "Блоков не найдено.", vbInformation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДобавитьРазделители | 297 · 300 | For i = secs.count To 1 Step -1 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 299 · 302 | If s = 1 Then | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 300 · 303 | ShSv().Rows(1).Insert Shift:=xlDown | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 301 · 304 | CleanGapRow 1 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 302 · 305 | n = n + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 303 · 306 | ElseIf CStr(ShSv().Cells(s - 1, MARKCOL).value) &lt;&gt; "GAP" Then | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 304 · 307 | If RowIsBlank(s - 1) Then | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 305 · 308 | CleanGapRow s - 1 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 310 · 313 | n = n + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 313 · 316 | For s = 1 To LastUsedRow() | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 314 · 317 | If CStr(ShSv().Cells(s, MARKCOL).value) = "SEC" Then SetBlockBorders s | Адресация, оформление или управление состоянием рабочего листа |
| ДобавитьРазделители | 317 · 320 | MsgBox "Разделителей добавлено или помечено: " & n, vbInformation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДобавитьРазделители | 320 · 323 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ПоказатьБлоки | 325–326 · 328 | msg = "Активная ячейка: строка " & ActiveCell.row & vbCrLf & "LastUsedRow = " & LastUsedRow() & vbCrLf & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ПоказатьБлоки | 327 · 330 | For hh = 1 To LastUsedRow() + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ПоказатьБлоки | 328 · 331 | If CStr(ShSv().Cells(hh, MARKCOL).value) = "HDR" Then | Адресация, оформление или управление состоянием рабочего листа |
| ПоказатьБлоки | 329 · 332 | n = n + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ПоказатьБлоки | 331–333 · 334 | msg = msg & "Блок " & n & ": SEC=" & SecOfHdr(hh) & ", HDR=" & hh & ", конец=" & e & ", разделитель=" & IIf(CStr(ShSv().Cells(e + 1, MARKCOL).value) = "GAP", "есть", "НЕТ") & vbCrLf | Адресация, оформление или управление состоянием рабочего листа |
| ПоказатьБлоки | 336 · 339 | If n = 0 Then msg = msg & "Блоков не найдено." | Адресация, оформление или управление состоянием рабочего листа |
| ПоказатьБлоки | 337 · 340 | MsgBox msg, vbInformation, "Карта блоков" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ОбновитьСпискиУчастков | 345 · 348 | For r = 1 To LastUsedRow() | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСпискиУчастков | 346 · 349 | If CStr(ShSv().Cells(r, MARKCOL).value) = "SEC" Then | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСпискиУчастков | 349 · 352 | n = n + 1 | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСпискиУчастков | 355 · 358 | If Err.Number &lt;&gt; 0 Then | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСпискиУчастков | 356 · 359 | MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ОбновитьСпискиУчастков | 358 · 361 | MsgBox "Списки испытаний обновлены в блоках: " & n, vbInformation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| УдалитьУчасток | 368 · 371 | g = s - 1 | Адресация, оформление или управление состоянием рабочего листа |
| УдалитьУчасток | 369 · 372 | e = BlockEnd(s + 4) | Адресация, оформление или управление состоянием рабочего листа |
| УдалитьУчасток | 370–372 · 373 | If MsgBox("Удалить участок «" & CStr(ShSv().Cells(s, 1).value) & " / " & CStr(ShSv().Cells(s, 2).value) & "» со всеми позициями (строки " & g & "–" & e & ")?", vbQuestion + vbYesNo + vbDefaultButton2, "Удаление участка") &lt;&gt; vbYes Then GoTo fin | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| УдалитьУчасток | 373 · 376 | ShSv().Rows(g & ":" & e).Delete Shift:=xlUp | Адресация, оформление или управление состоянием рабочего листа |
| УдалитьУчасток | 377 · 380 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modLayoutValveDisplay

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| WriteValveDisplay | 19 · 22 | .NumberFormat = "@" | Адресация, оформление или управление состоянием рабочего листа |
| WriteValveDisplay | 24 · 27 | ws.Cells(r, col("Наименование")).Value2 = originalCaption | Адресация, оформление или управление состоянием рабочего листа |
| RefreshValveDisplayRow | 29 · 32 | valveCode = CStr(ws.Cells(r, col("Тип")).Value2) | Адресация, оформление или управление состоянием рабочего листа |
| RefreshValveDisplayRow | 31 · 34 | If modSort.IsOutsideBase(valveCode, CStr(ws.Cells(r, col("Статус")).Value2)) Then Exit Sub | Адресация, оформление или управление состоянием рабочего листа |
| RefreshValveDisplayRow | 32 · 35 | visibleCaption = CStr(ws.Cells(r, col("Наименование")).Value2) | Адресация, оформление или управление состоянием рабочего листа |
| RefreshValveDisplayRow | 34 · 37 | If Len(canonicalCaption) &gt; 0 Then WriteValveDisplay ws, r, canonicalCaption | Адресация, оформление или управление состоянием рабочего листа |
| RefreshValveDisplay | 47 · 50 | If CStr(ws.Cells(h, MARKCOL).Value2) = "HDR" Then | Адресация, оформление или управление состоянием рабочего листа |
| RefreshValveDisplay | 49 · 52 | For r = h + 1 To blockEndRow | Адресация, оформление или управление состоянием рабочего листа |
| RefreshValveDisplay | 50 · 53 | beforeCaption = CStr(ws.Cells(r, col("Наименование")).Value2) | Адресация, оформление или управление состоянием рабочего листа |
| RefreshValveDisplay | 52 · 55 | If beforeCaption &lt;&gt; CStr(ws.Cells(r, col("Наименование")).Value2) Then FormatPositionRows r, r | Адресация, оформление или управление состоянием рабочего листа |
| RefreshValveDisplay | 58 · 61 | If e &lt;&gt; 0 Then Err.Raise e, , errorText | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modLayoutWelds

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| PosDN | 18 · 21 | v = ws.Cells(r, col("D2")).value | Адресация, оформление или управление состоянием рабочего листа |
| PosDN | 24 · 27 | v = ws.Cells(r, col("DN")).value | Адресация, оформление или управление состоянием рабочего листа |
| PosDN | 28 · 31 | v = ws.Cells(r, col("D")).value | Адресация, оформление или управление состоянием рабочего листа |
| SectionDiameters | 42 · 45 | Set d = CreateObject("Scripting.Dictionary") | Адресация, оформление или управление состоянием рабочего листа |
| SectionDiameters | 43 · 46 | h = s + 4 | Адресация, оформление или управление состоянием рабочего листа |
| SectionDiameters | 59 · 62 | ReDim a(1 To n) | Адресация, оформление или управление состоянием рабочего листа |
| SectionDiameters | 60 · 63 | n = 0 | Адресация, оформление или управление состоянием рабочего листа |
| SectionDiameters | 62 · 65 | n = n + 1: a(n) = CDbl(k) | Адресация, оформление или управление состоянием рабочего листа |
| SectionDiameters | 65 · 68 | For j = i + 1 To n | Адресация, оформление или управление состоянием рабочего листа |
| HasCompanionFlanges | 96 · 99 | p = Split(CStr(ShSv().Cells(r, col("ПарамАрм")).value), "&#124;") | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСтыкиУчастка | 113 · 116 | Set old = CreateObject("Scripting.Dictionary") | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСтыкиУчастка | 114 · 117 | For i = 0 To JNT_MAX - 1 | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСтыкиУчастка | 127 · 130 | With ws.Range(ws.Cells(s, JNT_FIRST), ws.Cells(s + 3, SEC_LAST)) | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСтыкиУчастка | 136 · 139 | MsgBox "В участке больше " & JNT_MAX & " диаметров. Лишние в матрицу стыков не попали.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ОбновитьСтыкиУчастка | 143 · 146 | ws.Range(ws.Cells(s, c), ws.Cells(s, c + 1)).Merge | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСтыкиУчастка | 148 · 151 | ws.Cells(s + 1, c).value = v(0) | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСтыкиУчастка | 149 · 152 | ws.Cells(s + 1, c + 1).value = v(1) | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСтыкиУчастка | 150 · 153 | ws.Cells(s + 2, c).value = v(2) | Адресация, оформление или управление состоянием рабочего листа |
| ОбновитьСтыкиУчастка | 151 · 154 | ws.Cells(s + 2, c + 1).value = v(3) | Адресация, оформление или управление состоянием рабочего листа |
| ФорматМатрицыСтыков | 166 · 169 | ws.Range(ws.Cells(s, 10), ws.Cells(s + 2, 10)).Interior.Color = RGB(217, 217, 217) | Адресация, оформление или управление состоянием рабочего листа |
| ФорматМатрицыСтыков | 167 · 170 | With ws.Cells(s + 3, 10) | Адресация, оформление или управление состоянием рабочего листа |
| ФорматМатрицыСтыков | 176 · 179 | ws.Range(ws.Cells(s, c), ws.Cells(s, c + 1)).Interior.Color = RGB(217, 217, 217) | Адресация, оформление или управление состоянием рабочего листа |
| ФорматМатрицыСтыков | 177 · 180 | ws.Range(ws.Cells(s + 1, c), ws.Cells(s + 2, c + 1)).Interior.Color = RGB(255, 255, 0) | Адресация, оформление или управление состоянием рабочего листа |
| ФорматМатрицыСтыков | 178 · 181 | SetNumDV ws.Range(ws.Cells(s + 1, c), ws.Cells(s + 2, c + 1)) | Адресация, оформление или управление состоянием рабочего листа |
| ФорматМатрицыСтыков | 181 · 184 | With ws.Range(ws.Cells(s, 10), ws.Cells(s + 2, lastCol)) | Адресация, оформление или управление состоянием рабочего листа |
| ФорматМатрицыСтыков | 189 · 192 | For c = 10 To lastCol - 2 Step 2 | Адресация, оформление или управление состоянием рабочего листа |
| ФорматМатрицыСтыков | 190 · 193 | With ws.Range(ws.Cells(s, c), ws.Cells(s + 2, c)).Borders(xlEdgeRight) | Адресация, оформление или управление состоянием рабочего листа |
| SetNumDV | 207 · 210 | .ErrorTitle = "Недопустимое значение" | Адресация, оформление или управление состоянием рабочего листа |
| SetNumDV | 208 · 211 | .ErrorMessage = "Количество стыков — целое число от 0 и выше." | Адресация, оформление или управление состоянием рабочего листа |
| ПроверитьСтыкиУчастка | 222 · 225 | For i = 0 To JNT_MAX - 1 | Адресация, оформление или управление состоянием рабочего листа |
| ПроверитьСтыкиУчастка | 227 · 230 | tot = NumOf(ws.Cells(s + 1, c).value) | Адресация, оформление или управление состоянием рабочего листа |
| ПроверитьСтыкиУчастка | 228 · 231 | ang = NumOf(ws.Cells(s + 1, c + 1).value) | Адресация, оформление или управление состоянием рабочего листа |
| ПроверитьСтыкиУчастка | 229 · 232 | gar = NumOf(ws.Cells(s + 2, c).value) | Адресация, оформление или управление состоянием рабочего листа |
| ПроверитьСтыкиУчастка | 230 · 233 | gau = NumOf(ws.Cells(s + 2, c + 1).value) | Адресация, оформление или управление состоянием рабочего листа |
| ПроверитьСтыкиУчастка | 236 · 239 | ws.Range(ws.Cells(s + 1, c), ws.Cells(s + 2, c + 1)).Interior.Color = RGB(255, 199, 206) | Адресация, оформление или управление состоянием рабочего листа |
| ПроверитьСтыкиУчастка | 238 · 241 | ws.Range(ws.Cells(s + 1, c), ws.Cells(s + 2, c + 1)).Interior.Color = RGB(255, 255, 0) | Адресация, оформление или управление состоянием рабочего листа |
| ПроверитьСтыкиУчастка | 244 · 247 | MsgBox "Проверьте количество стыков:" & vbCrLf & vbCrLf & msg, vbExclamation, "Стыки" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modMenu

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 3 · 6 | Private Const MENU_TAG As String = "SvodMenu" | Именованная константа реализации или контракта модуля |
| Объявления | 4 · 7 | Private Const CB_POPUP As Long = 10 | Именованная константа реализации или контракта модуля |
| Объявления | 5 · 8 | Private Const CB_BUTTON As Long = 1 | Именованная константа реализации или контракта модуля |
| МенюПопап | 11 · 14 | Set bar = Application.CommandBars("Cell") | Операция реализации — см. условие и назначение процедуры |
| УдалитьКонтекстноеМеню | 25 · 28 | Set bar = Application.CommandBars("Cell") | Операция реализации — см. условие и назначение процедуры |
| УдалитьКонтекстноеМеню | 27 · 30 | For i = bar.Controls.count To 1 Step -1 | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 36 · 39 | Set bar = Application.CommandBars("Cell") | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 37 · 40 | Set pop = bar.Controls.Add(Type:=CB_POPUP, before:=1) | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 38 · 41 | pop.Caption = "Сводная спецификация" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 41 · 44 | c.Caption = "Редактировать участок…": c.OnAction = "modMenu.MenuSecEdit": c.tag = "tSecEdit" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 43 · 46 | c.Caption = "Добавить участок выше": c.OnAction = "modMenu.MenuSecAbove": c.tag = "tSecAbove" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 45 · 48 | c.Caption = "Добавить участок ниже": c.OnAction = "modMenu.MenuSecBelow": c.tag = "tSecBelow" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 47 · 50 | c.Caption = "Удалить участок…": c.OnAction = "modMenu.MenuSecDel": c.tag = "tSecDel" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 49 · 52 | c.Caption = "Редактировать / выбрать позицию…": c.OnAction = "modMenu.MenuPosEdit": c.tag = "tPosEdit" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 51 · 54 | c.Caption = "Добавить позицию выше": c.OnAction = "modMenu.MenuPosAddAbove": c.tag = "tPosAddAbove" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 53 · 56 | c.Caption = "Добавить позицию ниже": c.OnAction = "modMenu.MenuPosAdd": c.tag = "tPosAdd" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 55 · 58 | c.Caption = "Вставить пустую строку выше": c.OnAction = "modMenu.MenuRowInsertAbove": c.tag = "tRowInsAbove" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 57 · 60 | c.Caption = "Вставить пустую строку ниже": c.OnAction = "modMenu.MenuRowInsert": c.tag = "tRowIns" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 59 · 62 | c.Caption = "Очистить позицию": c.OnAction = "modMenu.MenuPosClear": c.tag = "tPosClear" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 61 · 64 | c.Caption = "Удалить строку позиции": c.OnAction = "modMenu.MenuRowDel": c.tag = "tRowDel" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 63 · 66 | c.Caption = "Добавить во временную базу…": c.OnAction = "modMenu.MenuTempAdd": c.tag = "tTemp": c.BeginGroup = True | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 65 · 68 | c.Caption = "Сортировать участок": c.OnAction = "modMenu.MenuSort": c.tag = "tSort": c.BeginGroup = True | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 67 · 70 | c.Caption = "Сортировать ВСЕ участки…": c.OnAction = "modMenu.MenuSortAll": c.tag = "tSortAll" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 69 · 72 | c.Caption = "Добавить участок здесь (в разделитель)": c.OnAction = "modMenu.MenuGapAdd": c.tag = "tGapAdd" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 71 · 74 | c.Caption = "Добавить участок": c.OnAction = "modMenu.MenuFreeAdd": c.tag = "tFreeAdd" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 73 · 76 | c.Caption = "Пересчитать испытания": c.OnAction = "modLayoutPressure.ПересчитатьИспытания": c.tag = "tCalc": c.BeginGroup = True | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 75 · 78 | c.Caption = "Перерисовать границы": c.OnAction = "modLayoutSections.ДобавитьРазделители": c.tag = "tBorders" | Операция реализации — см. условие и назначение процедуры |
| СоздатьКонтекстноеМеню | 77 · 80 | c.Caption = "Выпустить документ…": c.OnAction = "modWordStamp.ВыбратьВыходнойДокумент": c.tag = "tExport": c.BeginGroup = True | Операция реализации — см. условие и назначение процедуры |
| МенюПрименитьЗону | 86 · 89 | Public Sub МенюПрименитьЗону(ByVal z As String, Optional ByVal tempState As String = "") | Значение необязательного аргумента — контракт существующих вызовов |
| МенюПрименитьЗону | 99 · 102 | Case Else:  tags = "tFreeAdd,tSortAll,tCalc,tBorders" | Операция реализации — см. условие и назначение процедуры |
| МенюПрименитьЗону | 101 · 104 | tags = tags & ",tExport" | Операция реализации — см. условие и назначение процедуры |
| МенюПрименитьЗону | 102 · 105 | arr = Split(tags, ",") | Операция реализации — см. условие и назначение процедуры |
| МенюПрименитьЗону | 112 · 115 | If CStr(Ctl.tag) = "tTemp" Then Set cTemp = Ctl: Exit For | Операция реализации — см. условие и назначение процедуры |
| МенюПрименитьЗону | 115 · 118 | If z = "POS" And Len(tempState) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| МенюПрименитьЗону | 117 · 120 | If tempState = "SENT" Then | Операция реализации — см. условие и назначение процедуры |
| МенюПрименитьЗону | 118 · 121 | cTemp.Caption = "Уже есть во временной базе" | Операция реализации — см. условие и назначение процедуры |
| МенюПрименитьЗону | 121 · 124 | cTemp.Caption = "Добавить во временную базу…" | Операция реализации — см. условие и назначение процедуры |
| MenuSecEdit | 134 · 137 | If s = 0 Then MsgBox "Курсор не на описании участка.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuSecAbove | 141 · 144 | If s = 0 Then MsgBox "Курсор не на описании участка.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuSecAbove | 142 · 145 | modLayoutSections.ВставитьБлок s - 1 | Операция реализации — см. условие и назначение процедуры |
| MenuSecBelow | 148 · 151 | If s = 0 Then MsgBox "Курсор не на описании участка.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuSecBelow | 149 · 152 | e = modLayout.BlockEnd(s + 4) | Операция реализации — см. условие и назначение процедуры |
| MenuSecBelow | 150 · 153 | modLayoutSections.ВставитьБлок e + 1 | Операция реализации — см. условие и назначение процедуры |
| MenuSecDel | 156 · 159 | If s = 0 Then MsgBox "Курсор не на описании участка.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuPosEdit | 163 · 166 | If h = 0 Then MsgBox "Курсор не на строке позиции.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuPosEdit | 164 · 167 | k = CStr(ActiveCell.Worksheet.Cells(ActiveCell.row, modLayout.col("Тип")).value) | Операция реализации — см. условие и назначение процедуры |
| MenuPosEdit | 165 · 168 | If Len(k) &gt; 0 Then modEngine.OpenByType k, ActiveCell Else modEngine.PickAndOpen ActiveCell | Операция реализации — см. условие и назначение процедуры |
| MenuPosAddAbove | 171 · 174 | If modLayout.HdrOf(r) = 0 Then MsgBox "Курсор не на строке позиции.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuPosAddAbove | 173 · 176 | modEngine.PickAndOpen ActiveCell.Worksheet.Cells(r, modLayout.col("Наименование")) | Операция реализации — см. условие и назначение процедуры |
| MenuPosAdd | 179 · 182 | If modLayout.HdrOf(r) = 0 Then MsgBox "Курсор не на строке позиции.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuPosAdd | 181 · 184 | modEngine.PickAndOpen ActiveCell.Worksheet.Cells(r + 1, modLayout.col("Наименование")) | Операция реализации — см. условие и назначение процедуры |
| MenuRowInsert | 187 · 190 | If modLayout.HdrOf(r) = 0 Then MsgBox "Курсор не на строке позиции.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuRowInsert | 189 · 192 | If n = 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| MenuPosClear | 196 · 199 | If modLayout.HdrOf(r) = 0 Then MsgBox "Курсор не на строке позиции.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuRowDel | 203 · 206 | If modLayout.HdrOf(r) = 0 Then MsgBox "Курсор не на строке позиции.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| СпроситьКоличествоСтрок | 218 · 221 | If lastN &lt; 1 Then lastN = 1 | Операция реализации — см. условие и назначение процедуры |
| СпроситьКоличествоСтрок | 220–221 · 223 | s = InputBox("Сколько пустых строк вставить?" & vbCrLf & "Допустимо от 1 до 100.", "Количество строк", CStr(lastN)) | Операция реализации — см. условие и назначение процедуры |
| СпроситьКоличествоСтрок | 222 · 225 | If StrPtr(s) = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| СпроситьКоличествоСтрок | 225 · 228 | If IsNumeric(Replace(s, ",", ".")) Then | Операция реализации — см. условие и назначение процедуры |
| СпроситьКоличествоСтрок | 226 · 229 | v = CDbl(Replace(s, ",", ".")) | Операция реализации — см. условие и назначение процедуры |
| СпроситьКоличествоСтрок | 227 · 230 | If v = Int(v) And v &gt;= 1 And v &lt;= 100 Then | Операция реализации — см. условие и назначение процедуры |
| СпроситьКоличествоСтрок | 233 · 236 | MsgBox "Нужно целое число от 1 до 100.", vbExclamation, "Количество строк" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuRowInsertAbove | 240 · 243 | If modLayout.HdrOf(r) = 0 Then MsgBox "Курсор не на строке позиции.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuRowInsertAbove | 242 · 245 | If n = 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| MenuSort | 250 · 253 | If h = 0 Then | Операция реализации — см. условие и назначение процедуры |
| MenuSort | 252 · 255 | If s &gt; 0 Then h = s + 4 | Операция реализации — см. условие и назначение процедуры |
| MenuSort | 254 · 257 | If h = 0 Then MsgBox "Курсор не внутри участка.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuTempAdd | 265 · 268 | If HdrOf(r) = 0 Then MsgBox "Курсор не на строке позиции.", vbExclamation: Exit Sub | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MenuTempAdd | 266 · 269 | If Len(СостояниеВнеБазы(r)) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| MenuTempAdd | 267 · 270 | MsgBox "Эта позиция уже в базе.", vbInformation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modPaint

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 12 · 15 | Private Const PI As Double = 3.14159265358979 | Математическая константа окружности |
| IsGasFlow | 17 · 20 | If Len(f) = 0 Then Exit Function | Параметр обработки, записи или диагностики в указанной процедуре |
| IsGasFlow | 18 · 21 | arr = Split(GAS_MARKERS, ",") | Операция реализации — см. условие и назначение процедуры |
| ElbowRadiusMm | 39 · 42 | key = code & "&#124;" & NumKey(ws.Cells(r, col("D")).Value2) & "&#124;" & NumKey(ws.Cells(r, col("S")).Value2) & "&#124;90" | Подбор или запись каталожной позиции по договору внутреннего массива |
| ElbowRadiusMm | 44 · 47 | Err.Raise vbObjectError + 716, , "Строка " & r & ": нет радиуса отвода " & key | Параметр обработки, записи или диагностики в указанной процедуре |
| OuterD | 49 · 52 | v = ShSv().Cells(r, col("D")).value | Операция реализации — см. условие и назначение процедуры |
| NomDN | 55 · 58 | v = ShSv().Cells(r, col("DN")).value | Операция реализации — см. условие и назначение процедуры |
| NomDN | 59 · 62 | v = ShSv().Cells(r, col("DNсорт")).value | Операция реализации — см. условие и назначение процедуры |
| StoredLenM | 68 · 71 | v = ShSv().Cells(r, col("Длина")).value | Операция реализации — см. условие и назначение процедуры |
| ElbowAngle | 89 · 92 | v = ShSv().Cells(r, col("Угол")).value | Операция реализации — см. условие и назначение процедуры |
| ElbowAngle | 94 · 97 | ElbowAngle = 90 | Операция реализации — см. условие и назначение процедуры |
| PaintAreaOfRow | 102 · 105 | code = UCase$(Trim$(CStr(ws.Cells(r, col("Тип")).value))) | Проверка результата поиска или подготовка выборки |
| PaintAreaOfRow | 104 · 107 | q = PositiveCellValue(ws.Cells(r, col("Кол-во")).Value2) | Проверка результата поиска или подготовка выборки |
| PaintAreaOfRow | 110 · 113 | un = Trim$(CStr(ws.Cells(r, col("Ед.изм.")).value)) | Проверка результата поиска или подготовка выборки |
| PaintAreaOfRow | 117 · 120 | L = dnM * (ang * PI / 180#) | Параметр обработки, записи или диагностики в указанной процедуре |
| SectionPaintAreas | 138 · 141 | Dim a(1 To 3) As Double, miss As Boolean, area As Double, t As Variant | Операция реализации — см. условие и назначение процедуры |
| SectionPaintAreas | 140 · 143 | h = s + 4 | Операция реализации — см. условие и назначение процедуры |
| SectionPaintAreas | 143 · 146 | ins = LCase$(Trim$(CStr(ws.Cells(s + 3, 2).value))) | Операция реализации — см. условие и назначение процедуры |
| SectionPaintAreas | 144 · 147 | flow = CStr(ws.Cells(s, 2).value) | Операция реализации — см. условие и назначение процедуры |
| SectionPaintAreas | 145 · 148 | insulated = (Len(ins) &gt; 0 And InStr(ins, "без изоляции") = 0) | Операция реализации — см. условие и назначение процедуры |
| SectionPaintAreas | 153 · 156 | a(3) = a(3) + area | Операция реализации — см. условие и назначение процедуры |
| SectionPaintAreas | 155 · 158 | a(2) = a(2) + area | Операция реализации — см. условие и назначение процедуры |
| SectionPaintAreas | 157 · 160 | a(1) = a(1) + area | Операция реализации — см. условие и назначение процедуры |
| TotalPaintAreas | 166 · 169 | Dim ws As Worksheet, r As Long, a(1 To 3) As Double, t As Variant, i As Long | Операция реализации — см. условие и назначение процедуры |
| TotalPaintAreas | 168 · 171 | missingRows = 0 | Операция реализации — см. условие и назначение процедуры |
| TotalPaintAreas | 173 · 176 | For i = 1 To 3 | Операция реализации — см. условие и назначение процедуры |

### modRecognize

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| RecognizeAndWrite | 41 · 44 | If posA = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 42 · 45 | segA = Left$(sFull, posA - 1): segB = Mid$(sFull, posA + 3) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 43 · 46 | core = Mid$(segA, 7) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 45 · 48 | core = Left$(core, posB - 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 47 · 50 | dMain = ToNum(parts(0)): thk = ToNum(parts(1)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 49 · 52 | grp = parts(0): stl = parts(1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 55 · 58 | core = Mid$(sFull, 7) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 57 · 60 | If podk Then core = Mid$(core, 3) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 59 · 62 | core = Left$(core, posB - 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 62 · 65 | ang = ToNum(parts(0)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 68 · 71 | dMain = ToNum(parts(0)): thk = ToNum(parts(1)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 78 · 81 | core = Mid$(sFull, 9) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 80 · 83 | If podk Then core = Mid$(core, 3) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 82 · 85 | core = Left$(core, posB - 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 86 · 89 | segA = parts(0): segBr = parts(1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 88 · 91 | dBr = ToNum(parts(0)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 89 · 92 | branchWall = ToNum(parts(1)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 91 · 94 | segA = core: dBr = 0 | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 94 · 97 | dMain = ToNum(parts(0)): thk = ToNum(parts(1)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 95 · 98 | If dBr = 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 99 · 102 | If TeeRow(dMain, thk, dBr, branchWall) = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 104 · 107 | core = Mid$(sFull, 9) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 106 · 109 | If podk Then core = Mid$(core, 3) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 113 · 116 | lenMm = 0 | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 115 · 118 | If posA &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 117 · 120 | core = Left$(core, posA - 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 120 · 123 | core = Left$(core, posB - 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 123 · 126 | segA = parts(0): segBr = parts(1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 125 · 128 | dMain = ToNum(parts(0)): thk = ToNum(parts(1)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 127 · 130 | dBr = ToNum(parts(0)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 128 · 131 | branchWall = ToNum(parts(1)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 129 · 132 | If lenMm = 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 131 · 134 | If vals.count = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 132 · 135 | If vals.count = 1 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 133 · 136 | lenMm = CDbl(vals(1)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 136 · 139 | If lenMm = 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 142 · 145 | If TransRow(dMain, thk, dBr, branchWall, lenMm) = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 147 · 150 | core = Mid$(sFull, 8) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 149 · 152 | core = Left$(core, posB - 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 151 · 154 | dMain = ToNum(parts(0)): thk = ToNum(parts(1)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 152 · 155 | typ = parts(2): upl = parts(4) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 153 · 156 | stl = Mid$(parts(5), 4): grk = parts(6) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 166 · 169 | core = Left$(core, posB - 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 168 · 171 | iTyp = CLng(parts(0)): dMain = ToNum(parts(1)): thk = ToNum(parts(2)): stl = parts(3) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 171 · 174 | core = Mid$(sFull, 10) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 173 · 176 | core = Left$(core, posB - 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 175 · 178 | dMain = ToNum(parts(0)): thk = ToNum(parts(1)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 176 · 179 | upl = parts(2): stl = Mid$(parts(4), 4): grk = parts(5) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 179 · 182 | core = Mid$(sFull, 10) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 181 · 184 | If podk Then core = Mid$(core, 3) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 183 · 186 | core = Left$(core, posB - 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 186 · 189 | dMain = ToNum(parts(0)): thk = ToNum(parts(1)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 195 · 198 | If PosDN = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 197 · 200 | For i = PosDN + 2 To Len(line1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 199 · 202 | dnStr = dnStr & Mid$(line1, i, 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 207 · 210 | If posPN = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 209 · 212 | For i = posPN + 2 To Len(line1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 210 · 213 | cH = Mid$(line1, i, 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 218 · 221 | thk = CDbl(pnStr) * 10 | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 229 · 232 | sTmp = Mid$(vLines(li), posA + 10) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 231 · 234 | If posB &gt; 0 Then vThread = Left$(sTmp, posB - 1) Else vThread = sTmp | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 238 · 241 | vKl = Trim$(Mid$(vLines(li), posA + 19)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 244 · 247 | If posA &gt; 1 And posB &gt; 1 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 245 · 248 | vTFrom = Trim$(Mid$(vLines(li), posA + 2, posB - posA - 2)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 246 · 249 | vTTo = Trim$(Mid$(vLines(li), posB + 2)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 248 · 251 | ElseIf posB &gt; 1 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 249 · 252 | vTTo = Trim$(Mid$(vLines(li), posB + 2)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 255 · 258 | vKorp = Trim$(Mid$(vLines(li), posA + 18)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 260 · 263 | vKlim = Trim$(Mid$(vLines(li), posA + 24)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 265 · 268 | vSred = Trim$(Mid$(vLines(li), posA + 15)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 270 · 273 | If driveMode &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 274 · 277 | If Len(savedParams) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 278 · 281 | ReDim Preserve parts(0 To 8) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 297 · 300 | If PosDN = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 299 · 302 | For i = PosDN + 2 To Len(line1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 301 · 304 | dnStr = dnStr & Mid$(line1, i, 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 309 · 312 | If posPN = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 311 · 314 | For i = posPN + 2 To Len(line1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 312 · 315 | cH = Mid$(line1, i, 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 321 · 324 | thk = ToNum(pnStr) * 10 | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 323 · 326 | thk = CDbl(pnStr) * 10 | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 330 · 333 | vKl = Trim$(Mid$(vLines(li), posA + 19)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 336 · 339 | If posA &gt; 1 And posB &gt; 1 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 337 · 340 | vTFrom = Trim$(Mid$(vLines(li), posA + 2, posB - posA - 2)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 338 · 341 | vTTo = Trim$(Mid$(vLines(li), posB + 2)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 340 · 343 | ElseIf posB &gt; 1 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 341 · 344 | vTTo = Trim$(Mid$(vLines(li), posB + 2)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 347 · 350 | vKorp = Trim$(Mid$(vLines(li), posA + 18)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 352 · 355 | vKlim = Trim$(Mid$(vLines(li), posA + 24)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 357 · 360 | vSred = Trim$(Mid$(vLines(li), posA + 15)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 365 · 368 | If posA &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 387 · 390 | If posA &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 388 · 391 | zpSt = Trim$(Mid$(s, posA + 8)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 398 · 401 | If posA &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 399 · 402 | zfSt = Trim$(Mid$(s, posA + 8)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 407 · 410 | If posA &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 408 · 411 | ofTyp = Trim$(Mid$(s, posA + 4)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 415 · 418 | prTyp = Trim$(Mid$(s, posA + 11)) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 428 · 431 | If driveMode &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 429 · 432 | If ValveDriveMass(armCode, dMain, thk, driveMode) &lt;= 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 432 · 435 | If Len(savedParams) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 436 · 439 | vUpl = parts(6) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 437 · 440 | face = parts(19) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 438 · 441 | ReDim Preserve parts(0 To 17) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 447 · 450 | core = Mid$(sFull, 7, posB - 7) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 449 · 452 | dMain = ToNum(parts(0)): typ = parts(1): exec = parts(2): stl = parts(3) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 459 · 462 | If isWaste Then exec = Left$(exec, Len(exec) - 1) | Операция реализации — см. условие и назначение процедуры |
| RecognizeAndWrite | 461 · 464 | If isHole Then exec = Left$(exec, Len(exec) - 1) | Операция реализации — см. условие и назначение процедуры |
| ToNum | 473 · 476 | ToNum = CDbl(Replace(Trim$(txtVal), ",", ".")) | Операция реализации — см. условие и назначение процедуры |
| DriveInDescription | 488 · 491 | If UBound(lines) &lt; 1 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| DriveInDescription | 489 · 492 | For i = 1 To 3 | Операция реализации — см. условие и назначение процедуры |
| ExistingPoweredParams | 503 · 506 | If CStr(ws.Cells(r, col("Тип")).Value2) &lt;&gt; code Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ExistingPoweredParams | 504 · 507 | If ws.Cells(r, col("DN")).Value2 &lt;&gt; dn Or ws.Cells(r, col("PN")).Value2 &lt;&gt; pn Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ExistingPoweredParams | 505 · 508 | params = CStr(ws.Cells(r, col("ПарамАрм")).Value2) | Операция реализации — см. условие и назначение процедуры |
| RecognizeBoss | 514 · 517 | If StrComp(Right$(bossText, Len(bossSuffix)), bossSuffix, vbTextCompare) &lt;&gt; 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| RecognizeBoss | 516 · 519 | If UBound(bossParts) &lt;&gt; 3 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| RecognizeBoss | 519 · 522 | If StrComp(bossSteel, Trim$(bossParts(3)), vbTextCompare) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeBoss | 520–521 · 523 | RecognizeBoss = WriteBoss(tgt, Trim$(bossParts(0)), Trim$(bossParts(1)), Trim$(bossParts(2)), bossSteel, True) | Операция реализации — см. условие и назначение процедуры |
| SavedTransitionLength | 533–534 · 536 | If ws.Cells(r, col("D")).Value2 &lt;&gt; d Or ws.Cells(r, col("S")).Value2 &lt;&gt; t Or ws.Cells(r, col("D2")).Value2 &lt;&gt; d1 Or ws.Cells(r, col("S2")).Value2 &lt;&gt; T1 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| SavedTransitionLength | 535 · 538 | If Not IsNumeric(ws.Cells(r, col("Длина")).Value2) Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| SavedTransitionLength | 536 · 539 | storedLength = CDbl(ws.Cells(r, col("Длина")).Value2) | Операция реализации — см. условие и назначение процедуры |
| SavedTransitionLength | 537 · 540 | If TransRow(d, t, d1, T1, storedLength) &gt; 0 Then SavedTransitionLength = storedLength | Операция реализации — см. условие и назначение процедуры |

### modReportData

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| CollectAndAggregateSpec | 30–31 · 33 | Public Sub CollectAndAggregateSpec(ByRef items() As SpecItem, ByRef itemCnt As Long, Optional ByVal pipeCoeff As Double = 1#) | Значение необязательного аргумента — контракт существующих вызовов |
| CollectAndAggregateSpec | 40 · 43 | itemCnt = 0 | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 41 · 44 | Set ws = ThisWorkbook.Worksheets("Сводная") | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 42–43 · 45 | Set f = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious) | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 46 · 49 | If lastR &lt; 1 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 49 · 52 | For r = 1 To lastR | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 51 · 54 | If mk = "HDR" Then | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 56 · 59 | ElseIf mk = "SEC" Then | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 58 · 61 | h = 0 | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 59 · 62 | ElseIf mk &lt;&gt; "GAP" And h &gt; 0 And r &gt; h Then | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 60 · 63 | If cName &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 62 · 65 | If Len(nm) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 75 · 78 | If Len(localCode) &gt; 0 Then classifiedCode = localCode | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 82 · 85 | foundIdx = 0 | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 83 · 86 | If Not ValveDrivePowered(ValvePositionDrive(ws, r)) Or Len(Trim$(qz)) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 86 · 89 | If foundIdx &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 93 · 96 | itemCnt = itemCnt + 1 | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 94 · 97 | If itemCnt = 1 Then | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 95 · 98 | ReDim items(1 To 32) | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 97 · 100 | ReDim Preserve items(1 To UBound(items) * 2) | Операция реализации — см. условие и назначение процедуры |
| CollectAndAggregateSpec | 107 · 110 | items(idx).QtySum = IIf(hasQ, qtyVal, 0#) | Операция реализации — см. условие и назначение процедуры |
| FindSpecColumns | 123 · 126 | cName = 0: cQuiz = 0: cUnit = 0: cQty = 0: cMass1 = 0: cNote = 0: cType = 0 | Операция реализации — см. условие и назначение процедуры |
| FindSpecColumns | 124 · 127 | For c = 1 To 60 | Операция реализации — см. условие и назначение процедуры |
| FindSpecColumns | 138 · 141 | If cName = 0 Then cName = 2 | Операция реализации — см. условие и назначение процедуры |
| FindSpecColumns | 139 · 142 | If cQuiz = 0 Then cQuiz = 3 | Операция реализации — см. условие и назначение процедуры |
| FindSpecColumns | 140 · 143 | If cUnit = 0 Then cUnit = 4 | Операция реализации — см. условие и назначение процедуры |
| FindSpecColumns | 141 · 144 | If cQty = 0 Then cQty = 5 | Операция реализации — см. условие и назначение процедуры |
| FindSpecColumns | 142 · 145 | If cMass1 = 0 Then cMass1 = 6 | Операция реализации — см. условие и назначение процедуры |
| FindSpecColumns | 143 · 146 | If cNote = 0 Then cNote = 7 | Операция реализации — см. условие и назначение процедуры |
| FindSpecColumns | 144 · 147 | If cType = 0 Then cType = 0 | Операция реализации — см. условие и назначение процедуры |
| ReadColStr | 148 · 151 | If c &lt;= 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ReadQuantityValue | 153 · 156 | If c &gt; 0 Then ReadQuantityValue = ws.Cells(r, c).Value2 | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 161 · 164 | Set issueGroups = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 162 · 165 | For sectionRow = 1 To LastUsedRow() | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 163 · 166 | If CStr(ws.Cells(sectionRow, MARKCOL).Value2) = "SEC" Then | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 165 · 168 | hdrRow = sectionRow + 4 | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 166 · 169 | If CStr(ws.Cells(hdrRow, MARKCOL).Value2) = "HDR" Then | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 169 · 172 | For r = hdrRow + 1 To BlockEnd(hdrRow) | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 171 · 174 | If Len(positionText) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 173 · 176 | If Len(issueText) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 174 · 177 | issueCount = issueCount + 1 | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 175–176 · 178 | issueGroups(areaLabel) = issueGroups(areaLabel) & vbCrLf & "Строка " & r & " — " & positionText & " — " & issueText & "." | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 184 · 187 | If issueCount = 0 Then | Операция реализации — см. условие и назначение процедуры |
| PrecheckExportQuantities | 188 · 191 | reportDetails = "Позиций с отсутствующим или некорректным количеством: " & issueCount | Операция реализации — см. условие и назначение процедуры |
| ReadColQty | 198 · 201 | outQty = 0 | Операция реализации — см. условие и назначение процедуры |
| ReadColQty | 199 · 202 | If c &gt; 0 Then outQty = PositiveCellValue(ws.Cells(r, c).Value2) | Операция реализации — см. условие и назначение процедуры |
| ReadColQty | 200 · 203 | outHasQty = (outQty &gt; 0) | Операция реализации — см. условие и назначение процедуры |
| MassCanPrint | 204 · 207 | If c &gt; 0 Then MassCanPrint = (PositiveCellValue(ws.Cells(r, c).Value2) &gt; 0) | Операция реализации — см. условие и назначение процедуры |
| FindMatchingSpecItem | 216 · 219 | For i = 1 To itemCnt | Операция реализации — см. условие и назначение процедуры |
| FindMatchingSpecItem | 217–218 · 220 | If StrComp(items(i).NameText, nm, vbBinaryCompare) = 0 And items(i).NonstandardGroup = localCode And items(i).FittingVariant = variantKey Then | Операция реализации — см. условие и назначение процедуры |
| FindMatchingSpecItem | 219 · 222 | If StrComp(items(i).QuizSheet, qz, vbBinaryCompare) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| FindMatchingSpecItem | 220 · 223 | If StrComp(items(i).UnitText, un, vbBinaryCompare) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| FindMatchingSpecItem | 221 · 224 | If StrComp(items(i).UnitMassText, m1, vbBinaryCompare) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| FindMatchingSpecItem | 222 · 225 | If StrComp(items(i).NoteText, nt, vbBinaryCompare) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| FindMatchingSpecItem | 231 · 234 | FindMatchingSpecItem = 0 | Операция реализации — см. условие и назначение процедуры |
| SortSpecItems | 238 · 241 | ReDim keys(1 To itemCnt) | Операция реализации — см. условие и назначение процедуры |
| SortSpecItems | 239 · 242 | ReDim sortedItems(1 To itemCnt) | Операция реализации — см. условие и назначение процедуры |
| SortSpecItems | 240 · 243 | For i = 1 To itemCnt | Операция реализации — см. условие и назначение процедуры |
| SortSpecItems | 244 · 247 | For i = 1 To itemCnt | Операция реализации — см. условие и назначение процедуры |
| SortSpecItems | 247 · 250 | For i = 1 To itemCnt | Операция реализации — см. условие и назначение процедуры |
| FormatNumberClean | 255 · 258 | FormatNumberClean = Replace(CStr(Application.WorksheetFunction.Round(d, 2)), ".", ",") | Операция реализации — см. условие и назначение процедуры |
| AppendAKZSpecItems | 262 · 265 | If missingRows &gt; 0 Then Tick "ВНИМАНИЕ: строк с недостающими данными окраски: " & missingRows | Операция реализации — см. условие и назначение процедуры |
| AppendAKZSpecItems | 263 · 266 | If n = 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| AppendAKZSpecItems | 264 · 267 | If itemCnt = 0 Then | Операция реализации — см. условие и назначение процедуры |
| AppendAKZSpecItems | 265 · 268 | ReDim items(1 To n) | Операция реализации — см. условие и назначение процедуры |
| AppendAKZSpecItems | 267 · 270 | ReDim Preserve items(1 To itemCnt + n) | Операция реализации — см. условие и назначение процедуры |
| AppendAKZSpecItems | 270 · 273 | itemCnt = itemCnt + 1 | Операция реализации — см. условие и назначение процедуры |
| AppendAKZSpecItems | 274 · 277 | .SpecSection = 7 | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 289 · 292 | itemCount = 0 | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 292 · 295 | ReDim items(1 To e - h) | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 293 · 296 | Set foundItems = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 295 · 298 | For r = h + 1 To e | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 297 · 300 | If Len(nm) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 307 · 310 | key = "" | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 309 · 312 | key = key & Len(part) & ":" & part | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 311 · 314 | If ValveDrivePowered(ValvePositionDrive(ws, r)) And Len(Trim$(quiz)) = 0 Then key = key & "&#124;" & r | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 318 · 321 | itemCount = itemCount + 1 | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 335 · 338 | If itemCount &lt; 2 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 336 · 339 | ReDim keys(1 To itemCount) | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 337 · 340 | ReDim sortedItems(1 To itemCount) | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 338 · 341 | For i = 1 To itemCount | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 342 · 345 | For i = 1 To itemCount | Операция реализации — см. условие и назначение процедуры |
| CollectVtItems | 345 · 348 | For i = 1 To itemCount | Операция реализации — см. условие и назначение процедуры |
| VtQuantity | 354 · 357 | VtQuantity = "" | Операция реализации — см. условие и назначение процедуры |
| ReportFittingVariant | 360 · 363 | Select Case CStr(ws.Cells(r, col("Тип")).Value2) | Операция реализации — см. условие и назначение процедуры |

### modSettings

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ResolveProjectFolder | 9 · 12 | enteredPath = Replace(Trim$(configuredPath), "/", "\") | Операция реализации — см. условие и назначение процедуры |
| ResolveProjectFolder | 10 · 13 | If Len(enteredPath) = 0 Then enteredPath = defaultSubfolder | Операция реализации — см. условие и назначение процедуры |
| ResolveProjectFolder | 11 · 14 | If Left$(enteredPath, 2) = "\\" Or Mid$(enteredPath, 2, 2) = ":\" Then | Операция реализации — см. условие и назначение процедуры |
| ResolveProjectFolder | 14 · 17 | ResolveProjectFolder = ThisWorkbook.path & "\" & enteredPath | Операция реализации — см. условие и назначение процедуры |
| SettingsFolderAvailable | 20–21 · 23 | SettingsFolderAvailable = CreateObject("Scripting.FileSystemObject").FolderExists( ResolveProjectFolder(configuredPath, "")) | Операция реализации — см. условие и назначение процедуры |
| StoreProjectFolders | 26 · 29 | Dim pathValues(1 To 3, 1 To 1) As Variant, basesChanged As Boolean | Операция реализации — см. условие и назначение процедуры |
| StoreProjectFolders | 27 · 30 | pathValues(1, 1) = Trim$(baseFolder) | Операция реализации — см. условие и назначение процедуры |
| StoreProjectFolders | 28 · 31 | pathValues(2, 1) = Trim$(templateFolder) | Операция реализации — см. условие и назначение процедуры |
| StoreProjectFolders | 29 · 32 | pathValues(3, 1) = Trim$(signaturesFolder) | Операция реализации — см. условие и назначение процедуры |
| StoreProjectFolders | 30 · 33 | basesChanged = (StrComp(CStr(Лист3.Range("B1").Value2), pathValues(1, 1), vbTextCompare) &lt;&gt; 0) | Операция реализации — см. условие и назначение процедуры |
| StoreProjectFolders | 31 · 34 | With Лист3.Range("B1:B3") | Операция реализации — см. условие и назначение процедуры |
| StoreProjectFolders | 32 · 35 | .NumberFormat = "@" | Операция реализации — см. условие и назначение процедуры |
| CompactDocumentNames | 42 · 45 | CompactDocumentNames = (CStr(Лист3.Cells(IIf(isVt, 5, 4), 2).Value2) = "2") | Операция реализации — см. условие и назначение процедуры |
| StoreDocumentNameFormats | 46 · 49 | Dim formatValues(1 To 2, 1 To 1) As Variant | Операция реализации — см. условие и назначение процедуры |
| StoreDocumentNameFormats | 47 · 50 | formatValues(1, 1) = IIf(compactSo, 2, 1) | Операция реализации — см. условие и назначение процедуры |
| StoreDocumentNameFormats | 48 · 51 | formatValues(2, 1) = IIf(compactVt, 2, 1) | Операция реализации — см. условие и назначение процедуры |
| StoreDocumentNameFormats | 49 · 52 | Лист3.Range("B4:B5").Value2 = formatValues | Операция реализации — см. условие и назначение процедуры |
| ReleaseUsesSignatures | 56 · 59 | ReleaseUsesSignatures = (CStr(Лист3.Range("B6").Value2) &lt;&gt; "0") | Операция реализации — см. условие и назначение процедуры |
| StoreReleaseMode | 65 · 68 | Лист3.Range("B6").Value2 = IIf(useSignatures, 1, 0) | Операция реализации — см. условие и назначение процедуры |
| CompactValveDisplay | 70 · 73 | CompactValveDisplay = (CStr(Лист3.Range("B8").Value2) = "1") | Операция реализации — см. условие и назначение процедуры |
| RibbonToggleCompactValves | 78 · 81 | Лист3.Range("B8").Value2 = IIf(pressed, 1, 0) | Операция реализации — см. условие и назначение процедуры |

### modSort

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 9 · 12 | NumberKey(1 To 8) As Double | Операция реализации — см. условие и назначение процедуры |
| Объявления | 10 · 13 | TextKey(1 To 8) As String | Операция реализации — см. условие и назначение процедуры |
| Объявления | 13 · 16 | Private mNonstandardAnchor(1 To 15) As ElementSortKey | Операция реализации — см. условие и назначение процедуры |
| Объявления | 18 · 21 | Private Const UNKNOWN_RANK As Long = 2147483647 | Именованная константа реализации или контракта модуля |
| PrepareElementSort | 22 · 25 | Set mType = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| PrepareElementSort | 23 · 26 | Set mTypeSequence = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| PrepareElementSort | 24 · 27 | n = SprRows("tTypes") | Операция реализации — см. условие и назначение процедуры |
| PrepareElementSort | 27 · 30 | If Len(code) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| PrepareElementSort | 29 · 32 | If Not IsNumeric(priority) Then Err.Raise vbObjectError + 145, , "В tTypes не задан ПорядокТипа для " & code | Параметр обработки, записи или диагностики в указанной процедуре |
| PrepareElementSort | 34 · 37 | Set mSteels = CatalogOrder("tSteels") | Операция реализации — см. условие и назначение процедуры |
| PrepareElementSort | 35 · 38 | Set mGroups = CatalogOrder("tGroups") | Операция реализации — см. условие и назначение процедуры |
| PrepareNonstandardAnchors | 62 · 65 | nsLastGroup = nsGroup - 1 | Операция реализации — см. условие и назначение процедуры |
| CatalogOrder | 78 · 81 | Set result = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| CatalogOrder | 82 · 85 | If Len(labelText) &gt; 0 And Not result.Exists(labelText) Then result.Add labelText, i | Операция реализации — см. условие и назначение процедуры |
| IsOutsideBase | 88 · 91 | IsOutsideBase = (Len(Trim$(typeCode)) = 0 Or UCase$(Trim$(statusText)) = "НЕТ В БАЗЕ") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 96 · 99 | data = ws.Range(ws.Cells(r, 1), ws.Cells(r, SVC_FIRST + UBound(SvcNames()))).Value2 | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 97 · 100 | If Len(Trim$(SortFieldText(data, "Наименование"))) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 98 · 101 | result.Bucket = 2 | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 101 · 104 | code = UCase$(Trim$(SortFieldText(data, "Тип"))) | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 103 · 106 | If Len(nsKind) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 105 · 108 | result.TextKey(1) = SortFieldText(data, "Наименование") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 108 · 111 | If IsOutsideBase(code, SortFieldText(data, "Статус")) Then | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 109 · 112 | result.Bucket = 1 | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 112 · 115 | If Not mType.Exists(code) Then Err.Raise vbObjectError + 146, , "Строка " & r & ": в tTypes нет типа " & code | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FillElementSortKey | 113 · 116 | result.ValvePriority = 12 | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 116 · 119 | d = SortFieldNumber(data, "D") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 117 · 120 | d2 = SortFieldNumber(data, "D2") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 118 · 121 | wall = SortFieldNumber(data, "S") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 119 · 122 | wall2 = SortFieldNumber(data, "S2") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 120 · 123 | dn = SortFieldNumber(data, "DN") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 121 · 124 | pn = SortFieldNumber(data, "PN") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 122 · 125 | steelCode = UCase$(Trim$(SortFieldText(data, "Сталь"))) | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 123 · 126 | execCode = Trim$(SortFieldText(data, "Исполн")) | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 124 · 127 | checkedRank = IIf(UCase$(Trim$(SortFieldText(data, "Подк"))) = "П", 0, 1) | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 129 · 132 | .NumberKey(1) = -dn | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 130 · 133 | .NumberKey(2) = -pn | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 131 · 134 | .NumberKey(3) = SortFieldNumber(data, "№ввода") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 132 · 135 | .ValvePriority = ValveSortPriority(code, ValveDriveFromParams(code, SortFieldText(data, "ПарамАрм"))) | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 134 · 137 | .NumberKey(1) = -d | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 135 · 138 | .NumberKey(2) = -wall | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 136 · 139 | AddCatalogKey result, 3, mGroups, UCase$(Trim$(SortFieldText(data, "Группа"))), False | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 137 · 140 | AddCatalogKey result, 4, mSteels, steelCode | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 139 · 142 | .NumberKey(1) = checkedRank | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 140 · 143 | .NumberKey(2) = -d | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 141 · 144 | .NumberKey(3) = -wall | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 142 · 145 | AddCatalogKey result, 4, mSteels, steelCode | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 143 · 146 | .NumberKey(5) = -SortFieldNumber(data, "Угол") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 145 · 148 | If d2 = 0 Then d2 = d | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 147 · 150 | .NumberKey(1) = checkedRank | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 148 · 151 | .NumberKey(2) = -d | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 149 · 152 | .NumberKey(3) = -d2 | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 150 · 153 | .NumberKey(4) = -wall | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 151 · 154 | .NumberKey(5) = -wall2 | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 152 · 155 | AddCatalogKey result, 6, mSteels, steelCode | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 154 · 157 | .NumberKey(1) = checkedRank | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 156 · 159 | .NumberKey(3) = -d | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 157 · 160 | .NumberKey(4) = -d2 | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 158 · 161 | .NumberKey(5) = -wall | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 159 · 162 | .NumberKey(6) = -wall2 | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 160 · 163 | .NumberKey(7) = -SortFieldNumber(data, "Длина") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 161 · 164 | AddCatalogKey result, 8, mSteels, steelCode | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 163 · 166 | .NumberKey(1) = checkedRank | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 164 · 167 | .NumberKey(2) = -d | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 165 · 168 | .NumberKey(3) = -wall | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 166 · 169 | AddCatalogKey result, 4, mSteels, steelCode | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 168 · 171 | .NumberKey(1) = -d | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 169 · 172 | FillSupportOrder result, code, execCode, SortFieldText(data, "КлючБазы") & SortFieldText(data, "КлючПозиции"), steelCode | Подбор или запись каталожной позиции по договору внутреннего массива |
| FillElementSortKey | 172 · 175 | .NumberKey(2) = -dn | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 173 · 176 | .NumberKey(3) = -pn | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 176 · 179 | AddCatalogKey result, 6, mSteels, steelCode | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 179 · 182 | .NumberKey(1) = SortFieldNumber(data, "Исполн") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 180 · 183 | .TextKey(2) = SortFieldText(data, "ПарамАрм") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 181 · 184 | .NumberKey(3) = SortFieldNumber(data, "Длина") | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 182 · 185 | AddCatalogKey result, 4, mSteels, steelCode | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 185 · 188 | .NumberKey(2) = -dn | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 186 · 189 | .NumberKey(3) = -pn | Операция реализации — см. условие и назначение процедуры |
| FillElementSortKey | 188 · 191 | AddCatalogKey result, 5, mSteels, steelCode | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 197 · 200 | cutout = (Right$(plainExec, 1) = "в") | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 198 · 201 | If cutout Then plainExec = Left$(plainExec, Len(plainExec) - 1) | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 199 · 202 | hole = (Right$(plainExec, 1) = "О") | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 200 · 203 | If hole Then plainExec = Left$(plainExec, Len(plainExec) - 1) | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 201 · 204 | welded = (InStr(plainExec, "С") &gt; 0) | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 202 · 205 | plainExec = Replace(plainExec, "С", "") | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 206 · 209 | .NumberKey(2) = IIf(welded, 1, 0) | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 207 · 210 | executionNo = Mid$(plainExec, 2) | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 208 · 211 | .NumberKey(3) = UNKNOWN_RANK | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 209 · 212 | If IsNumeric(executionNo) Then .NumberKey(3) = CDbl(executionNo) | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 210 · 213 | .NumberKey(4) = IIf(cutout, 0, 1) | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 211 · 214 | If code = "SUP_KH" Then .NumberKey(5) = IIf(InStr(baseKeyText, "&#124;У") &gt; 0, 0, 1) | Параметр обработки, записи или диагностики в указанной процедуре |
| FillSupportOrder | 215 · 218 | .NumberKey(2) = IIf(welded, 1, 0) | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 219 · 222 | .NumberKey(3) = IIf(hole, 0, 1) | Операция реализации — см. условие и назначение процедуры |
| FillSupportOrder | 222 · 225 | If .NumberKey(6) = UNKNOWN_RANK Then .TextKey(6) = steelCode | Операция реализации — см. условие и назначение процедуры |
| SortFieldText | 228 · 231 | v = data(1, col(fieldName)) | Операция реализации — см. условие и назначение процедуры |
| SortFieldNumber | 234 · 237 | v = data(1, col(fieldName)) | Операция реализации — см. условие и назначение процедуры |
| KeyComesBefore | 274 · 277 | If a.Bucket &gt; 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| KeyComesBefore | 291 · 294 | For i = 1 To 8 | Операция реализации — см. условие и назначение процедуры |
| KeyComesBefore | 297 · 300 | If comparison &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| KeyComesBefore | 298 · 301 | KeyComesBefore = (comparison &lt; 0) | Операция реализации — см. условие и назначение процедуры |
| SortElementOrder | 306 · 309 | If itemCount = 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| SortElementOrder | 307 · 310 | ReDim sortedIndex(1 To itemCount) | Операция реализации — см. условие и назначение процедуры |
| SortElementOrder | 308 · 311 | ReDim workOrder(1 To itemCount) | Операция реализации — см. условие и назначение процедуры |
| SortElementOrder | 309 · 312 | For i = 1 To itemCount | Операция реализации — см. условие и назначение процедуры |
| SortElementOrder | 312 · 315 | MergeSortElements keys, sortedIndex, workOrder, 1, itemCount | Операция реализации — см. условие и назначение процедуры |
| MergeSortElements | 319 · 322 | midIndex = (lo + hi) \ 2 | Операция реализации — см. условие и назначение процедуры |
| MergeSortElements | 321 · 324 | MergeSortElements keys, sortedIndex, workOrder, midIndex + 1, hi | Операция реализации — см. условие и назначение процедуры |
| MergeSortElements | 323 · 326 | j = midIndex + 1 | Операция реализации — см. условие и назначение процедуры |
| MergeSortElements | 327 · 330 | j = j + 1 | Операция реализации — см. условие и назначение процедуры |
| MergeSortElements | 330 · 333 | i = i + 1 | Операция реализации — см. условие и назначение процедуры |
| MergeSortElements | 333 · 336 | j = j + 1 | Операция реализации — см. условие и назначение процедуры |
| MergeSortElements | 336 · 339 | i = i + 1 | Операция реализации — см. условие и назначение процедуры |

### modStampSync

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| SyncStampEdit | 29 · 32 | Set sourceCell = changedSheet.Range("G1") | Операция реализации — см. условие и назначение процедуры |
| SyncStampEdit | 33 · 36 | SplitStampCode CStr(otherSheet.Range("G1").Value2), otherBase, otherSuffix | Операция реализации — см. условие и назначение процедуры |
| SyncStampEdit | 38–39 · 41 | If StrComp(baseCode, previousBase, vbBinaryCompare) &lt;&gt; 0 And StrComp(baseCode, otherBase, vbBinaryCompare) &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| SyncStampEdit | 40 · 43 | WriteStampValue otherSheet.Range("G1"), baseCode & otherSuffix | Операция реализации — см. условие и назначение процедуры |
| SyncStampEdit | 46 · 49 | If errorCode &lt;&gt; 0 Then Err.Raise errorCode, "modStampSync.SyncStampEdit", errorText | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| СкопироватьДанныеШтампов | 63 · 66 | For rowNo = 6 To 11 | Операция реализации — см. условие и назначение процедуры |
| СкопироватьДанныеШтампов | 71 · 74 | If errorCode &lt;&gt; 0 Then Err.Raise errorCode, "modStampSync.СкопироватьДанныеШтампов", errorText | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WriteStampValue | 84 · 87 | If Len(fieldValue) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| WriteStampValue | 87 · 90 | destination.Value2 = "'" & fieldValue | Операция реализации — см. условие и назначение процедуры |
| SplitStampCode | 106 · 109 | dotAt = InStrRev(stampCode, ".") | Операция реализации — см. условие и назначение процедуры |
| SplitStampCode | 107 · 110 | If dotAt = 0 Then | Операция реализации — см. условие и назначение процедуры |
| SplitStampCode | 109 · 112 | ending = "" | Операция реализации — см. условие и назначение процедуры |
| SplitStampCode | 111 · 114 | commonCode = Left$(stampCode, dotAt - 1) | Операция реализации — см. условие и назначение процедуры |

### modTemp

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 3 · 6 | Private Const TEMP_SHEET As String = "Временная база" | Именованная константа реализации или контракта модуля |
| Объявления | 4 · 7 | Private Const TEMP_TABLE As String = "tTemp" | Именованная константа реализации или контракта модуля |
| TempAuthor | 13 · 16 | s = "" | Операция реализации — см. условие и назначение процедуры |
| TempAuthor | 15 · 18 | If Len(s) = 0 Then s = Trim$(Environ$("Username")) | Операция реализации — см. условие и назначение процедуры |
| TempFileTag | 21 · 24 | s = Trim$(Environ$("Username")) | Операция реализации — см. условие и назначение процедуры |
| TempFileTag | 22 · 25 | If Len(s) = 0 Then s = Trim$(Application.UserName) | Операция реализации — см. условие и назначение процедуры |
| TempFileTag | 23 · 26 | If Len(s) = 0 Then s = "user" | Операция реализации — см. условие и назначение процедуры |
| TempFileTag | 24 · 27 | For i = 1 To Len(s) | Операция реализации — см. условие и назначение процедуры |
| TempFileTag | 25 · 28 | cH = Mid$(s, i, 1) | Операция реализации — см. условие и назначение процедуры |
| TempFileTag | 26 · 29 | If InStr("\/:*?""&lt;&gt;&#124; .,", cH) &gt; 0 Then cH = "_" | Операция реализации — см. условие и назначение процедуры |
| TempFileTag | 29 · 32 | If Len(res) = 0 Then res = "user" | Операция реализации — см. условие и назначение процедуры |
| TempFilePath | 34 · 37 | TempFilePath = basePath() & "temp_base_" & TempFileTag() & ".xlsx" | Операция реализации — см. условие и назначение процедуры |
| NormTempName | 38 · 41 | s = Replace(s, vbLf, " ") | Операция реализации — см. условие и назначение процедуры |
| NormTempName | 39 · 42 | s = Replace(s, vbCr, " ") | Операция реализации — см. условие и назначение процедуры |
| NormTempName | 40 · 43 | s = Replace(s, Chr$(160), " ") | Операция реализации — см. условие и назначение процедуры |
| NormTempName | 42 · 45 | Do While InStr(s, "  ") &gt; 0 | Операция реализации — см. условие и назначение процедуры |
| NormTempName | 43 · 46 | s = Replace(s, "  ", " ") | Операция реализации — см. условие и назначение процедуры |
| TempKey | 55 · 58 | If numericMass &lt;= 0 Or Len(normalizedName) = 0 Or Len(normalizedUnit) = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| TempKey | 56 · 59 | TempKey = Len(normalizedName) & ":" & normalizedName & Len(normalizedUnit) & ":" & normalizedUnit & Str$(numericMass) | Операция реализации — см. условие и назначение процедуры |
| FindOpenBookLocal | 67 · 70 | If StrComp(w.FullName, sPath, vbTextCompare) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| EnsureNames | 79 · 82 | Set mNames = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| EnsureNames | 86 · 89 | If Dir(sPath) = "" Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| EnsureNames | 93 · 96 | Set wb = Application.Workbooks.Open(sPath, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False) | Операция реализации — см. условие и назначение процедуры |
| EnsureNames | 98 · 101 | If tempKindIndex &gt; 0 And lo.ListRows.count &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| EnsureNames | 102 · 105 | If Not IsError(a(i, 1)) And Not IsError(a(i, 3)) And Not IsError(a(i, tempKindIndex)) Then | Операция реализации — см. условие и назначение процедуры |
| EnsureNames | 103 · 106 | tempIdentity = TempKey(CStr(a(i, 1)), CStr(a(i, 3)), a(i, 2)) | Операция реализации — см. условие и назначение процедуры |
| EnsureNames | 104–105 · 107 | If Len(tempIdentity) &gt; 0 And Len(Trim$(CStr(a(i, tempKindIndex)))) &gt; 0 Then mNames(tempIdentity) = CanonicalNonstandardType(CStr(a(i, tempKindIndex))) | Операция реализации — см. условие и назначение процедуры |
| TempKindColumnIndex | 125 · 128 | TempKindColumnIndex = lo.ListColumns("Тип элемента").Index | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 146 · 149 | If Len(tempIdentity) = 0 Then Err.Raise vbObjectError + 73, , "Заполните наименование, единицу и массу." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДобавитьВоВременнуюБазу | 149 · 152 | If Dir(basePath(), vbDirectory) = "" Then | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 150 · 153 | Err.Raise vbObjectError + 71, , "Не найдена папка баз:" & vbCrLf & basePath() | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДобавитьВоВременнуюБазу | 155 · 158 | If Dir(sPath) = "" Then | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 156 · 159 | If changeTypeOnly Then Err.Raise vbObjectError + 74, , "Файл временной базы отсутствует." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДобавитьВоВременнуюБазу | 159 · 162 | Set ws = wb.Worksheets(1) | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 163 · 166 | Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:I1"), , xlYes) | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 165 · 168 | ws.Rows(1).Font.Bold = True | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 166 · 169 | ws.Columns("A").ColumnWidth = 70 | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 167 · 170 | ws.Columns("B").ColumnWidth = 12 | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 168 · 171 | ws.Columns("C").ColumnWidth = 9 | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 169 · 172 | ws.Columns("D").ColumnWidth = 12 | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 170 · 173 | ws.Columns("E").ColumnWidth = 22 | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 171 · 174 | ws.Columns("F").ColumnWidth = 28 | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 172 · 175 | ws.Columns("G").ColumnWidth = 14 | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 173 · 176 | ws.Columns("H").ColumnWidth = 34 | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 174 · 177 | ws.Columns("I").ColumnWidth = 30 | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 178 · 181 | If wasOpen Then Err.Raise vbObjectError + 75, , "Закройте открытую временную базу и повторите." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДобавитьВоВременнуюБазу | 179 · 182 | Set wb = Application.Workbooks.Open(sPath, UpdateLinks:=0, AddToMru:=False) | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 180–182 · 183 | If wb.ReadOnly Then Err.Raise vbObjectError + 72, , "Файл временной базы открыт только для чтения (занят)." & vbCrLf & "Закройте его и повторите." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДобавитьВоВременнуюБазу | 187–188 · 190 | If TempKey(CStr(entry.Range.Cells(1, 1).Value2), CStr(entry.Range.Cells(1, 3).Value2), entry.Range.Cells(1, 2).Value2) = tempIdentity Then | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 193–194 · 196 | If changeTypeOnly And lr Is Nothing Then Err.Raise vbObjectError + 76, , "Соответствующая запись во временной базе отсутствует." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДобавитьВоВременнуюБазу | 195 · 198 | If TempKindColumnIndex(lo) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 197 · 200 | tempTypeColumn.name = "Тип элемента" | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 199 · 202 | Set tempTypeColumn = lo.ListColumns("Тип элемента") | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 202 · 205 | currentClassification = CStr(lr.Range.Cells(1, tempTypeColumn.Index).Value2) | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 203 · 206 | If Not changeTypeOnly And Len(Trim$(currentClassification)) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 208 · 211 | lr.Range.Cells(1, tempTypeColumn.Index).Value2 = classifiedCode | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 212 · 215 | lr.Range.Cells(1, 1).value = nm | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 213 · 216 | lr.Range.Cells(1, 2).value = mass | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 214 · 217 | lr.Range.Cells(1, 2).NumberFormat = "0.00" | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 215 · 218 | lr.Range.Cells(1, 3).value = unit | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 216 · 219 | lr.Range.Cells(1, 4).value = Date | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 217 · 220 | lr.Range.Cells(1, 4).NumberFormat = "dd.mm.yyyy" | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 218 · 221 | lr.Range.Cells(1, 5).value = TempAuthor() | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 219 · 222 | lr.Range.Cells(1, 6).value = sec | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 220 · 223 | lr.Range.Cells(1, 7).value = "Новый" | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 221 · 224 | lr.Range.Cells(1, 9).value = ThisWorkbook.name | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 222 · 225 | If Not tempTypeColumn Is Nothing Then lr.Range.Cells(1, tempTypeColumn.Index).Value2 = classifiedCode | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 223 · 226 | lr.Range.Cells(1, 1).WrapText = True | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 226 · 229 | wb.SaveAs Filename:=sPath, FileFormat:=51 | Операция реализации — см. условие и назначение процедуры |
| ДобавитьВоВременнуюБазу | 255 · 258 | MsgBox "Классификация сохранена в прежнем виде. Не удалось обновить временную базу:" & vbCrLf & errD, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ДобавитьВоВременнуюБазу | 257–258 · 260 | MsgBox "Данные позиции остались в «Сводной». Повторите команду, когда база станет доступна." & vbCrLf & "Не удалось записать во временную базу:" & vbCrLf & errD, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| NonstandardGroup | 278 · 281 | NonstandardGroup = nsIndex + 1 | Операция реализации — см. условие и назначение процедуры |
| CanonicalNonstandardType | 311 · 314 | If Len(Trim$(nsStoredKind)) = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| CanonicalNonstandardType | 313 · 316 | CanonicalNonstandardType = nsLabels(NonstandardGroup(nsStoredKind) - 1) | Операция реализации — см. условие и назначение процедуры |
| LocalNonstandardType | 318 · 321 | rowStatus = CStr(ws.Cells(r, col("Статус")).Value2) | Операция реализации — см. условие и назначение процедуры |
| LocalNonstandardType | 319 · 322 | If rowStatus = "НЕСТАНДАРТ" Or rowStatus = "НЕСТАНДАРТ ОТПРАВЛЕН" Then | Операция реализации — см. условие и назначение процедуры |
| LocalNonstandardType | 320 · 323 | LocalNonstandardType = CanonicalNonstandardType(CStr(ws.Cells(r, col("ПарамАрм")).Value2)) | Операция реализации — см. условие и назначение процедуры |
| PositionTempKey | 326 · 329 | rawName = ws.Cells(r, col("Наименование")).Value2 | Операция реализации — см. условие и назначение процедуры |
| PositionTempKey | 327 · 330 | rawUnit = ws.Cells(r, col("Ед.изм.")).Value2 | Операция реализации — см. условие и назначение процедуры |
| PositionTempKey | 329 · 332 | PositionTempKey = TempKey(CStr(rawName), CStr(rawUnit), ws.Cells(r, col("Масса 1 ед")).Value2) | Операция реализации — см. условие и назначение процедуры |
| SetRegisteredType | 333 · 336 | ws.Cells(r, col("ПарамАрм")).Value2 = classifiedCode | Операция реализации — см. условие и назначение процедуры |
| SetRegisteredType | 334 · 337 | ws.Cells(r, col("КлючПозиции")).Value2 = PositionTempKey(ws, r) | Операция реализации — см. условие и назначение процедуры |
| SetRegisteredType | 335 · 338 | ws.Cells(r, col("Статус")).Value2 = "НЕСТАНДАРТ ОТПРАВЛЕН" | Операция реализации — см. условие и назначение процедуры |
| RecognizeLocalNonstandard | 341 · 344 | If Not identityEdited And Len(LocalNonstandardType(ws, r)) &gt; 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| RecognizeLocalNonstandard | 344 · 347 | If Len(tempIdentity) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeLocalNonstandard | 352 · 355 | For sourceRow = 1 To LastUsedRow() | Операция реализации — см. условие и назначение процедуры |
| RecognizeLocalNonstandard | 364 · 367 | If Len(classifiedCode) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| RecognizeLocalNonstandard | 366 · 369 | ElseIf Len(oldClass) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| KeepRegisteredIdentity | 374 · 377 | If CStr(ws.Cells(r, col("Статус")).Value2) &lt;&gt; "НЕСТАНДАРТ ОТПРАВЛЕН" Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| KeepRegisteredIdentity | 376 · 379 | If Len(tempIdentity) &gt; 0 Then KeepRegisteredIdentity = (CStr(ws.Cells(r, col("КлючПозиции")).Value2) = tempIdentity) | Операция реализации — см. условие и назначение процедуры |
| StoreRegisteredIdentities | 382 · 385 | For r = 1 To LastUsedRow() | Операция реализации — см. условие и назначение процедуры |
| StoreRegisteredIdentities | 383 · 386 | If CStr(ws.Cells(r, col("Статус")).Value2) = "НЕСТАНДАРТ ОТПРАВЛЕН" Then | Операция реализации — см. условие и назначение процедуры |
| StoreRegisteredIdentities | 384–385 · 387 | If Len(CStr(ws.Cells(r, col("КлючПозиции")).Value2)) = 0 Then ws.Cells(r, col("КлючПозиции")).Value2 = PositionTempKey(ws, r) | Операция реализации — см. условие и назначение процедуры |
| ApplyRegisteredType | 392 · 395 | For hdrRow = 1 To LastUsedRow() | Операция реализации — см. условие и назначение процедуры |
| ApplyRegisteredType | 393 · 396 | If CStr(ws.Cells(hdrRow, MARKCOL).Value2) = "HDR" Then | Операция реализации — см. условие и назначение процедуры |
| ApplyRegisteredType | 396 · 399 | For r = hdrRow + 1 To areaEndRow | Операция реализации — см. условие и назначение процедуры |
| ApplyRegisteredType | 397 · 400 | If Len(CStr(ws.Cells(r, col("Тип")).Value2)) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| SaveLocalNonstandard | 415 · 418 | If h &lt;= 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| SaveLocalNonstandard | 416 · 419 | alreadySent = (CStr(ws.Cells(r, col("Статус")).Value2) = "НЕСТАНДАРТ ОТПРАВЛЕН") | Операция реализации — см. условие и назначение процедуры |
| SaveLocalNonstandard | 423 · 426 | If ДобавитьВоВременнуюБазу(itemName, unitMass, unitValue, "", classifiedCode, True) Then | Операция реализации — см. условие и назначение процедуры |
| SaveLocalNonstandard | 429 · 432 | If Len(LocalNonstandardType(ws, r)) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| SaveLocalNonstandard | 431 · 434 | ws.Cells(r, col("Наименование")).Value2 = itemName | Операция реализации — см. условие и назначение процедуры |
| SaveLocalNonstandard | 432 · 435 | ws.Cells(r, col("Ед.изм.")).Value2 = unitValue | Операция реализации — см. условие и назначение процедуры |
| SaveLocalNonstandard | 433 · 436 | ws.Cells(r, col("Масса 1 ед")).Value2 = unitMass | Операция реализации — см. условие и назначение процедуры |
| SaveLocalNonstandard | 435 · 438 | ws.Cells(r, col("ПарамАрм")).Value2 = classifiedCode | Операция реализации — см. условие и назначение процедуры |
| SaveLocalNonstandard | 436 · 439 | ws.Cells(r, col("Статус")).Value2 = "НЕСТАНДАРТ" | Операция реализации — см. условие и назначение процедуры |
| SaveLocalNonstandard | 450 · 453 | MsgBox "Не удалось завершить запись позиции: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modTestPressure

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ClearStressCache | 20 · 23 | mLoadError = "" | Операция реализации — см. условие и назначение процедуры |
| TextKey | 27 · 30 | TextKey = UCase$(Trim$(Replace(CStr(v), ChrW(160), " "))) | Операция реализации — см. условие и назначение процедуры |
| ReadStressTable | 49 · 52 | If lo.DataBodyRange Is Nothing Then Err.Raise vbObjectError + 701, , "Пустая таблица " & tableName | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ReadStressTable | 50 · 53 | names = Split(headers, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| ReadStressTable | 52 · 55 | ReDim out(1 To lo.ListRows.count, 1 To UBound(names) + 1) | Операция реализации — см. условие и назначение процедуры |
| ReadStressTable | 56 · 59 | out(i, j + 1) = data(i, c) | Операция реализации — см. условие и назначение процедуры |
| LoadStressData | 68 · 71 | reason = "" | Операция реализации — см. условие и назначение процедуры |
| LoadStressData | 72 · 75 | path = modDB.basePath() & "direct.xlsx" | Операция реализации — см. условие и назначение процедуры |
| LoadStressData | 82 · 85 | Set wb = Application.Workbooks.Open(path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False, Notify:=False) | Операция реализации — см. условие и назначение процедуры |
| LoadStressData | 95 · 98 | reason = "справочник напряжений: " & msg | Операция реализации — см. условие и назначение процедуры |
| CurveAt | 113 · 116 | result = 0# | Операция реализации — см. условие и назначение процедуры |
| CurveAt | 114 · 117 | Set seen = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| CurveAt | 140 · 143 | CurveAt = (result &gt; 0#) | Операция реализации — см. условие и назначение процедуры |
| ProfileRatio | 199 · 202 | count = count + 1: match = i | Операция реализации — см. условие и назначение процедуры |
| ProfileRatio | 201 · 204 | pending = pending + 1 | Операция реализации — см. условие и назначение процедуры |
| ProfileRatio | 211 · 214 | why = "профиль отключен: " & note | Операция реализации — см. условие и назначение процедуры |
| ProfileRatio | 213 · 216 | why = "нет профиля для " & code & ", " & steel & ", " & nd & ", группа " & grp & ", D=" & diameter & ", S=" & CStr(wall) | Операция реализации — см. условие и назначение процедуры |
| RowRatio | 237 · 240 | why = "труба не подтверждена каталогом": Exit Function | Операция реализации — см. условие и назначение процедуры |
| RowRatio | 239 · 242 | steel = SteelKey(ws.Cells(r, col("Сталь")).Value2) | Операция реализации — см. условие и назначение процедуры |
| RowRatio | 240 · 243 | grp = TextKey(ws.Cells(r, col("Группа")).Value2) | Операция реализации — см. условие и назначение процедуры |
| RowRatio | 241 · 244 | wall = ws.Cells(r, col("S")).Value2 | Операция реализации — см. условие и назначение процедуры |
| RowRatio | 242 · 245 | d = ws.Cells(r, col("D")).Value2 | Операция реализации — см. условие и назначение процедуры |
| RowRatio | 244 · 247 | why = "не определены D и S трубы": Exit Function | Операция реализации — см. условие и назначение процедуры |
| RowRatio | 248 · 251 | why = "некорректные D и S трубы": Exit Function | Операция реализации — см. условие и назначение процедуры |
| TrySectionStressRatio | 267 · 270 | minRatio = 0#: missing = "" | Операция реализации — см. условие и назначение процедуры |
| TrySectionStressRatio | 279 · 282 | v = ws.Cells(s + 1, 4).Value2 | Операция реализации — см. условие и назначение процедуры |
| TrySectionStressRatio | 282 · 285 | last = BlockEnd(s + 4) | Операция реализации — см. условие и назначение процедуры |
| TrySectionStressRatio | 285 · 288 | why = "ошибка значения в наименовании или типе" | Операция реализации — см. условие и назначение процедуры |
| TrySectionStressRatio | 288 · 291 | positionName = TextKey(ws.Cells(r, 2).Value2) | Операция реализации — см. условие и назначение процедуры |
| TrySectionStressRatio | 289 · 292 | code = TextKey(ws.Cells(r, col("Тип")).Value2) | Операция реализации — см. условие и назначение процедуры |
| TrySectionStressRatio | 298 · 301 | why = "неподдерживаемый тип трубы: " & code | Операция реализации — см. условие и назначение процедуры |
| TrySectionStressRatio | 302 · 305 | why = "не определен тип или наименование" | Операция реализации — см. условие и назначение процедуры |
| TrySectionStressRatio | 308 · 311 | n = n + 1 | Операция реализации — см. условие и назначение процедуры |
| TrySectionStressRatio | 320 · 323 | minRatio = 0# | Операция реализации — см. условие и назначение процедуры |
| TrySectionStressRatio | 321 · 324 | missing = "стр. " & r & ": " & Err.Description | Операция реализации — см. условие и назначение процедуры |

### modValveMass

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Ctl | 7 · 10 | Set Ctl = f.Controls("fraMass").Controls(nm) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FormDn | 14 · 17 | FormDn = val(Replace(CStr(f.Controls("cboDN").Text), ",", ".")) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FormPn | 19 · 22 | With f.Controls("cboPN") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FormPn | 21 · 24 | If .ListIndex &gt;= 0 Then FormPn = CDbl(.value) | Операция реализации — см. условие и назначение процедуры |
| FmtMass | 26 · 29 | FmtMass = Format$(d, "0.00") | Операция реализации — см. условие и назначение процедуры |
| ParseMass | 33 · 36 | t = Replace(Trim$(s), Chr$(160), "") | Операция реализации — см. условие и назначение процедуры |
| ParseMass | 34 · 37 | t = Replace(t, " ", "") | Операция реализации — см. условие и назначение процедуры |
| ParseMass | 36 · 39 | For i = 1 To Len(t) | Операция реализации — см. условие и назначение процедуры |
| ParseMass | 37 · 40 | cH = Mid$(t, i, 1) | Операция реализации — см. условие и назначение процедуры |
| ParseMass | 38 · 41 | If cH &gt;= "0" And cH &lt;= "9" Then | Операция реализации — см. условие и назначение процедуры |
| ParseMass | 39 · 42 | ElseIf cH = "," Or cH = "." Then | Операция реализации — см. условие и назначение процедуры |
| ParseMass | 40 · 43 | nSep = nSep + 1 | Операция реализации — см. условие и назначение процедуры |
| ParseMass | 41 · 44 | If nSep &gt; 1 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ParseMass | 46 · 49 | ParseMass = val(Replace(t, ",", ".")) | Операция реализации — см. условие и назначение процедуры |
| MassFromParams | 52 · 55 | If Len(Trim$(params)) = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| MassFromParams | 53 · 56 | p = Split(params, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| MassFromParams | 56 · 59 | MassFromParams = val(Replace(p(idx), ",", ".")) | Операция реализации — см. условие и назначение процедуры |
| ParamsFromForm | 61 · 64 | Dim p(0 To 17) As String, i As Long | Операция реализации — см. условие и назначение процедуры |
| ParamsFromForm | 64 · 67 | p(7) = IIf(f.Controls("chkZP").value, "1", "0") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ParamsFromForm | 65 · 68 | p(8) = CStr(f.Controls("cboZPExec").Text) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ParamsFromForm | 66 · 69 | p(9) = CStr(f.Controls("cboZPSteel").Text) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ParamsFromForm | 67 · 70 | p(10) = IIf(f.Controls("chkZF").value, "1", "0") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ParamsFromForm | 68 · 71 | p(11) = CStr(f.Controls("cboZFSteel").Text) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ParamsFromForm | 69 · 72 | p(12) = IIf(f.Controls("chkOF").value, "1", "0") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ParamsFromForm | 70 · 73 | p(13) = CStr(f.Controls("cboOFTyp").Text) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ParamsFromForm | 71 · 74 | p(14) = IIf(f.Controls("chkPR").value, "1", "0") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ParamsFromForm | 72 · 75 | p(15) = CStr(f.Controls("cboPRTyp").Text) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ParamsFromForm | 73 · 76 | p(16) = IIf(f.Controls("chkSH").value, "1", "0") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ParamsFromForm | 74 · 77 | p(17) = IIf(f.Controls("chkG").value, "1", "0") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ParamsFromForm | 75 · 78 | ParamsFromForm = Join(p, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| UplFromForm | 81 · 84 | UplFromForm = CStr(f.Controls("cboUpl").Text) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MassControl | 96 · 99 | Set MassControl = Ctl(f, CStr(Choose(massField + 1, "txtBaseMass", "txtDriveMass", "txtTotalMass"))) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| StoredMassEdits | 100 · 103 | Dim massParts() As String, fieldStart As Long, i As Long, edits(0 To 2) As Variant | Операция реализации — см. условие и назначение процедуры |
| StoredMassEdits | 101 · 104 | If Len(params) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| StoredMassEdits | 102 · 105 | massParts = Split(params, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| StoredMassEdits | 104 · 107 | If UBound(massParts) &gt;= fieldStart + 2 Then | Операция реализации — см. условие и назначение процедуры |
| StoredMassEdits | 105 · 108 | For i = 0 To 2 | Операция реализации — см. условие и назначение процедуры |
| StoredMassEdits | 106 · 109 | If Len(massParts(fieldStart + i)) &gt; 0 Then edits(i) = val(Replace(massParts(fieldStart + i), ",", ".")) | Операция реализации — см. условие и назначение процедуры |
| AppendMassEdits | 121 · 124 | massParts = Split(params, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| AppendMassEdits | 123 · 126 | ReDim Preserve massParts(0 To fieldStart + 2) | Операция реализации — см. условие и назначение процедуры |
| AppendMassEdits | 124 · 127 | For i = 0 To 2 | Операция реализации — см. условие и назначение процедуры |
| AppendMassEdits | 127 · 130 | AppendMassEdits = Join(massParts, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| FinalValveMass | 132 · 135 | If Not IsEmpty(edits(0)) Then bodyMass = edits(0) | Операция реализации — см. условие и назначение процедуры |
| FinalValveMass | 133 · 136 | If driveMass &gt; 0 And Not IsEmpty(edits(1)) Then driveMass = edits(1) | Операция реализации — см. условие и назначение процедуры |
| FinalValveMass | 134 · 137 | If Not IsEmpty(edits(2)) Then | Операция реализации — см. условие и назначение процедуры |
| FinalValveMass | 135 · 138 | FinalValveMass = edits(2) | Операция реализации — см. условие и назначение процедуры |
| MassInit | 144 · 147 | Dim calc As Variant, legacy(0 To 2) As Variant | Операция реализации — см. условие и назначение процедуры |
| MassInit | 145 · 148 | MassResetField f, code, 2 | Операция реализации — см. условие и назначение процедуры |
| MassInit | 150 · 153 | If storedBase &gt; 0 And Abs(storedBase - catalogBase) &gt; 0.00001 Then | Операция реализации — см. условие и назначение процедуры |
| MassInit | 152 · 155 | legacy(0) = calc(0) - catalogBase + storedBase | Операция реализации — см. условие и назначение процедуры |
| MassInit | 159 · 162 | For i = 0 To 2 | Операция реализации — см. условие и назначение процедуры |
| MassInit | 162 · 165 | .tag = "manual" | Операция реализации — см. условие и назначение процедуры |
| MassSizeChanged | 173 · 176 | MassResetField f, code, 2 | Операция реализации — см. условие и назначение процедуры |
| MassResetField | 178 · 181 | MassControl(f, 2).tag = "" | Операция реализации — см. условие и назначение процедуры |
| MassResetField | 182 · 185 | If massField = 2 Then | Операция реализации — см. условие и назначение процедуры |
| MassResetField | 183 · 186 | MassControl(f, 0).tag = "" | Операция реализации — см. условие и назначение процедуры |
| MassResetField | 184 · 187 | MassControl(f, 1).tag = "" | Операция реализации — см. условие и назначение процедуры |
| MassResetField | 186 · 189 | MassControl(f, massField).tag = "" | Операция реализации — см. условие и назначение процедуры |
| MassResetField | 188 · 191 | MassControl(f, 2).tag = "" | Операция реализации — см. условие и назначение процедуры |
| MassKitChanged | 194 · 197 | MassResetField f, code, 0 | Операция реализации — см. условие и назначение процедуры |
| MassDriveChanged | 199 · 202 | MassResetField f, code, 1 | Операция реализации — см. условие и назначение процедуры |
| MassEdited | 204 · 207 | MassControl(f, massField).tag = "manual" | Операция реализации — см. условие и назначение процедуры |
| MassEdited | 205 · 208 | If massField &lt; 2 Then MassControl(f, 2).tag = "" | Операция реализации — см. условие и назначение процедуры |
| WriteCalculatedMass | 210 · 213 | If fieldControl.tag &lt;&gt; "" Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| WriteCalculatedMass | 211 · 214 | If amount &gt; 0 Then fieldControl.Text = CStr(amount) Else fieldControl.Text = "" | Операция реализации — см. условие и назначение процедуры |
| MassRefresh | 221 · 224 | WriteCalculatedMass MassControl(f, 2), calc(2) | Операция реализации — см. условие и назначение процедуры |
| MassRefresh | 225 · 228 | Ctl(f, "txtDriveMass").Visible = (driveMode &lt;&gt; 0) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MassRefresh | 226 · 229 | Ctl(f, "btnMassDrive").Visible = (driveMode &lt;&gt; 0) | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MassRefresh | 227 · 230 | With Ctl(f, "lblDriveMass") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MassRefresh | 228 · 231 | .Visible = (driveMode &lt;&gt; 0) | Операция реализации — см. условие и назначение процедуры |
| MassRefresh | 231 · 234 | For i = 0 To 1 | Операция реализации — см. условие и назначение процедуры |
| MassRefresh | 233 · 236 | If i = 0 Or driveMode &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| MassRefresh | 235 · 238 | If parsed And amount &gt; 0 Then sum = sum + amount | Операция реализации — см. условие и назначение процедуры |
| MassRefresh | 238 · 241 | WriteCalculatedMass MassControl(f, 2), sum | Операция реализации — см. условие и назначение процедуры |
| MassAsk | 244 · 247 | Dim calc As Variant, edits(0 To 2) As Variant, i As Long, amount As Double | Операция реализации — см. условие и назначение процедуры |
| MassAsk | 249 · 252 | For i = firstMassField To 2 | Операция реализации — см. условие и назначение процедуры |
| MassAsk | 250 · 253 | If i &lt;&gt; 1 Or ValveFormDrive(f) &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| MassAsk | 252 · 255 | labelText = Ctl(f, CStr(Choose(i + 1, "lblMassCap", "lblDriveMass", "lblTotalMass"))).Caption | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MassAsk | 254 · 257 | If Not parsed Or amount &lt;= 0 Then | Операция реализации — см. условие и назначение процедуры |
| MassAsk | 255 · 258 | MsgBox labelText & ". Введите положительное число.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| MassAsk | 259 · 262 | If fieldControl.tag = "manual" Then | Операция реализации — см. условие и назначение процедуры |
| MassAsk | 262–264 · 265 | If MsgBox(labelText & vbCrLf & "Введено: " & FmtMass(amount) & ". Расчёт: " & FmtMass(calc(i)) & "." & vbCrLf & "Оставить введённое значение?", vbYesNo + vbExclamation + vbDefaultButton2) &lt;&gt; vbYes Then | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ValveDrivePowered | 286 · 289 | ValveDrivePowered = (driveMode = 2 Or driveMode = 3) | Операция реализации — см. условие и назначение процедуры |
| ValveDriveMass | 295 · 298 | If catalogRow = 0 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| ValveDriveMass | 298 · 301 | If CDbl(driveWeightCell) &gt; 0 Then ValveDriveMass = CDbl(driveWeightCell) | Операция реализации — см. условие и назначение процедуры |
| ValveDriveFromParams | 310 · 313 | parts = Split(params, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| ValveParamsWithDrive | 319 · 322 | parts = Split(params, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| ValveParamsWithDrive | 320 · 323 | ReDim Preserve parts(0 To field) | Операция реализации — см. условие и назначение процедуры |
| ValveParamsWithDrive | 322 · 325 | ValveParamsWithDrive = Join(parts, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| ValvePositionDrive | 327 · 330 | code = CStr(ws.Cells(r, col("Тип")).Value2) | Операция реализации — см. условие и назначение процедуры |
| ValvePositionDrive | 330 · 333 | ValvePositionDrive = ValveDriveFromParams(code, CStr(ws.Cells(r, col("ПарамАрм")).Value2)) | Операция реализации — см. условие и назначение процедуры |
| RefreshValvePositionKey | 336 · 339 | code = CStr(ws.Cells(r, col("Тип")).Value2) | Операция реализации — см. условие и назначение процедуры |
| RefreshValvePositionKey | 339 · 342 | quiz = Trim$(CStr(ws.Cells(r, 3).Value2)) | Операция реализации — см. условие и назначение процедуры |
| RefreshValvePositionKey | 340–341 · 343 | key = ws.Cells(r, col("КлючБазы")).Value2 & "&#124;" & ws.Cells(r, col("ПарамАрм")).Value2 & "&#124;Управление=" & ValvePositionDrive(ws, r) & "&#124;ОЛ=" & Len(quiz) & ":" & quiz | Операция реализации — см. условие и назначение процедуры |
| RefreshValvePositionKey | 342 · 345 | ws.Cells(r, col("КлючПозиции")).Value2 = key | Операция реализации — см. условие и назначение процедуры |
| ValveFormDrive | 347 · 350 | With f.Controls("cboDrive") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ValveFormDrive | 348 · 351 | If .ListIndex &gt;= 0 Then ValveFormDrive = CLng(.List(.ListIndex, 1)) | Операция реализации — см. условие и назначение процедуры |
| UpdateValveDriveControls | 356 · 359 | With f.Controls("cboDrive") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| UpdateValveDriveControls | 358 · 361 | For i = 0 To 3 | Операция реализации — см. условие и назначение процедуры |
| UpdateValveDriveControls | 359 · 362 | If i = 0 Or ValveDriveMass(code, dn, pn, i) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| UpdateValveDriveControls | 361 · 364 | .List(.ListCount - 1, 1) = i | Операция реализации — см. условие и назначение процедуры |
| UpdateValveDriveControls | 362 · 365 | If i = driveMode Then selectedDriveIndex = .ListCount - 1 | Операция реализации — см. условие и назначение процедуры |
| ShowValveDriveFields | 373 · 376 | For Each name In Array("cboKL", "txtTFrom", "txtTTo", "cboKorp", "cboKlim", "txtSred") | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ShowValveDriveFields | 376 · 379 | f.Controls("lblDriveQuiz").Visible = powered | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ShowValveDriveFields | 377 · 380 | f.Controls("txtDriveQuiz").Visible = powered | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modWordCore

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 5 · 8 | Private Const TEMPLATE_SUBFOLDER As String = "Шаблоны_конечных_файлов" | Именованная константа реализации или контракта модуля |
| Объявления | 6 · 9 | Private Const TEMPLATE_NAME As String = "Шаблон.СО.dotx" | Именованная константа реализации или контракта модуля |
| Объявления | 7 · 10 | Private Const TEMPLATE_NAME_FALLBACK As String = "" | Именованная константа реализации или контракта модуля |
| Объявления | 9 · 12 | Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As LongPtr) | Технический контракт, обработка ошибки или математическая константа |
| Объявления | 11 · 14 | Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long) | Технический контракт, обработка ошибки или математическая константа |
| Tick | 22 · 25 | mLog = mLog & label & ": " & Format$(Timer - mT, "0.00") & " s" & vbCrLf | Параметр построения, размещения или сохранения документа Word |
| DumpTiming | 30 · 33 | Open OutFolder() & "_word_timing.txt" For Output As #f | Параметр построения, размещения или сохранения документа Word |
| WordSpeedOn | 43 · 46 | .DisplayAlerts = 0 | Параметр построения, размещения или сохранения документа Word |
| GetTemplatePath | 73 · 76 | templateFolder = ResolveProjectFolder(CStr(Лист3.Range("B2").Value2), TEMPLATE_SUBFOLDER) | Параметр построения, размещения или сохранения документа Word |
| GetTemplatePath | 74 · 77 | If Right$(templateFolder, 1) &lt;&gt; "\" Then templateFolder = templateFolder & "\" | Параметр построения, размещения или сохранения документа Word |
| GetTemplatePath | 75 · 78 | If (GetAttr(templateFolder & ".") And vbDirectory) = 0 Then GoTo unavailable | Параметр построения, размещения или сохранения документа Word |
| GetTemplatePath | 78 · 81 | If Len(Dir$(p)) &gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| GetTemplatePath | 82 · 85 | If Len(fallbackFile) &gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| GetTemplatePath | 84 · 87 | If Len(Dir$(p)) &gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| GetTemplatePath | 89 · 92 | templateProblem = "В папке шаблонов Word не найден шаблон:" & vbCrLf & templateFolder & firstFile | Параметр построения, размещения или сохранения документа Word |
| GetTemplatePath | 90 · 93 | If Len(fallbackFile) &gt; 0 Then templateProblem = templateProblem & " или " & fallbackFile | Параметр построения, размещения или сохранения документа Word |
| GetTemplatePath | 94–95 · 97 | templateProblem = "Папка шаблонов Word недоступна: " & templateFolder & vbCrLf & "Проверьте путь в ячейке B2 листа «Настройки» и доступ к папке." | Параметр построения, размещения или сохранения документа Word |
| NewDocFromTemplate | 101 · 104 | isDotx = (LCase$(Right$(tplPath, 5)) = ".dotx") | Параметр построения, размещения или сохранения документа Word |
| NewDocFromTemplate | 103 · 106 | For attempt = 1 To 10 | Параметр построения, размещения или сохранения документа Word |
| NewDocFromTemplate | 113 · 116 | If openError = 0 And Not docObj Is Nothing Then | Параметр построения, размещения или сохранения документа Word |
| NewDocFromTemplate | 118 · 121 | If openError = 0 Then Err.Raise vbObjectError + 102, "NewDocFromTemplate", "Word не вернул документ: " & tplPath | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| NewDocFromTemplate | 119 · 122 | If openError &lt;&gt; -2147418110 Then Err.Raise openError, openSource, openDescription & vbCrLf & tplPath | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| NewDocFromTemplate | 121 · 124 | Sleep 60 | Параметр построения, размещения или сохранения документа Word |
| NewDocFromTemplate | 123 · 126 | Err.Raise vbObjectError + 102, "NewDocFromTemplate", "Не удалось создать документ из шаблона." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| CreateWordWithRetry | 128 · 131 | For attempt = 1 To 10 | Параметр построения, размещения или сохранения документа Word |
| CreateWordWithRetry | 131 · 134 | Set appObj = CreateObject("Word.Application") | Параметр построения, размещения или сохранения документа Word |
| CreateWordWithRetry | 132 · 135 | If Err.Number = 0 And Not appObj Is Nothing Then | Параметр построения, размещения или сохранения документа Word |
| CreateWordWithRetry | 137 · 140 | If Err.Number &lt;&gt; -2147418110 Then | Параметр построения, размещения или сохранения документа Word |
| CreateWordWithRetry | 143 · 146 | Sleep 60 | Параметр построения, размещения или сохранения документа Word |
| CreateWordWithRetry | 145 · 148 | Err.Raise -2147418110, "CreateWordWithRetry", "Не удалось запустить Word." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SaveDocWithRetry | 152 · 155 | Set fs = CreateObject("Scripting.FileSystemObject") | Параметр построения, размещения или сохранения документа Word |
| SaveDocWithRetry | 155 · 158 | Err.Raise vbObjectError + 141, , "Папка сохранения недоступна: " & targetFolder | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SaveDocWithRetry | 159 · 162 | stem = Left$(desiredDocPath, InStrRev(desiredDocPath, ".") - 1) | Параметр построения, размещения или сохранения документа Word |
| SaveDocWithRetry | 160 · 163 | extension = Mid$(desiredDocPath, Len(stem) + 1) | Параметр построения, размещения или сохранения документа Word |
| SaveDocWithRetry | 164 · 167 | suffixNo = suffixNo + 1 | Параметр построения, размещения или сохранения документа Word |
| SaveDocWithRetry | 165 · 168 | candidate = stem & " (" & suffixNo & ")" & extension | Параметр построения, размещения или сохранения документа Word |
| SaveDocWithRetry | 175 · 178 | Err.Raise vbObjectError + 141, , "Не удалось создать файл в папке сохранения: " & targetFolder | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SaveDocWithRetry | 179 · 182 | For attempt = 1 To 2 | Параметр построения, размещения или сохранения документа Word |
| SaveDocWithRetry | 182 · 185 | wdDoc.SaveAs2 Filename:=candidate, FileFormat:=12, AddToRecentFiles:=False | Параметр построения, размещения или сохранения документа Word |
| SaveDocWithRetry | 185 · 188 | If saveError = 0 Then | Параметр построения, размещения или сохранения документа Word |
| SaveDocWithRetry | 189 · 192 | If saveError &lt;&gt; -2147418110 Then Exit For | Параметр построения, размещения или сохранения документа Word |
| SaveDocWithRetry | 191 · 194 | Sleep 60 | Параметр построения, размещения или сохранения документа Word |
| SaveDocWithRetry | 195 · 198 | If fs.GetFile(candidate).Size = 0 Then fs.DeleteFile candidate | Параметр построения, размещения или сохранения документа Word |
| SaveDocWithRetry | 198 · 201 | Err.Raise saveError, "SaveDocWithRetry", "Не удалось сохранить документ: " & candidate & vbCrLf & saveMessage | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| OutFolder | 214 · 217 | If Len(p) = 0 Then p = Environ$("USERPROFILE") & "\Documents" | Параметр построения, размещения или сохранения документа Word |
| OutFolder | 215 · 218 | If Right$(p, 1) &lt;&gt; "\" Then p = p & "\" | Параметр построения, размещения или сохранения документа Word |
| SafeFileName | 221 · 224 | s = Replace(Replace(Trim$(s), vbLf, " "), vbCr, " ") | Параметр построения, размещения или сохранения документа Word |
| SafeFileName | 224 · 227 | s = Replace(s, CStr(bad(i)), "_") | Параметр построения, размещения или сохранения документа Word |
| SafeFileName | 226 · 229 | If Len(s) = 0 Then s = "Документ" | Параметр построения, размещения или сохранения документа Word |
| SafeFileName | 227 · 230 | If Len(s) &gt; 150 Then s = Left$(s, 150) | Параметр построения, размещения или сохранения документа Word |

### modWordNotes

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 5 · 8 | Private Const REPORT_NOTES_WIDTH_MM As Double = 200 | Именованная константа реализации или контракта модуля |
| Объявления | 6 · 9 | Private Const REPORT_NOTES_HEIGHT_MM As Double = 55.1 | Именованная константа реализации или контракта модуля |
| FillReportNotes | 11 · 14 | If matches.count &lt;&gt; 1 Then | Параметр построения, размещения или сохранения документа Word |
| FillReportNotes | 12 · 15 | Err.Raise vbObjectError + 131, "FillReportNotes", "В нижнем колонтитуле первого листа ожидается один тег " & notesTag & "." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FillReportNotes | 14 · 17 | Set noteRange = matches(1).Range | Параметр построения, размещения или сохранения документа Word |
| FillReportNotes | 15 · 18 | If noteRange.StoryType &lt;&gt; 11 Then | Параметр построения, размещения или сохранения документа Word |
| FillReportNotes | 16 · 19 | Err.Raise vbObjectError + 132, "FillReportNotes", "Тег " & notesTag & " должен находиться в первом нижнем колонтитуле." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FillReportNotes | 19 · 22 | If Len(notesText) = 0 Then | Параметр построения, размещения или сохранения документа Word |
| FillReportNotes | 20 · 23 | noteRange.Text = " " | Параметр построения, размещения или сохранения документа Word |
| FillReportNotes | 24 · 27 | FormatReportNotes matches(1).Range | Параметр построения, размещения или сохранения документа Word |
| FillReportNotes | 25 · 28 | If Len(notesText) &gt; 0 Then FillReportNotes = ReportNotesOverflow(wdDoc.Application, notesText) | Параметр построения, размещения или сохранения документа Word |
| FormatReportNotes | 29 · 32 | noteRange.Font.name = "Times New Roman" | Параметр построения, размещения или сохранения документа Word |
| FormatReportNotes | 30 · 33 | noteRange.Font.Size = 11 | Параметр построения, размещения или сохранения документа Word |
| FormatReportNotes | 32 · 35 | .Alignment = 0 | Параметр построения, размещения или сохранения документа Word |
| FormatReportNotes | 33 · 36 | .SpaceBefore = 0 | Параметр построения, размещения или сохранения документа Word |
| FormatReportNotes | 34 · 37 | .SpaceAfter = 0 | Параметр построения, размещения или сохранения документа Word |
| FormatReportNotes | 35 · 38 | .LineSpacingRule = 4 | Параметр построения, размещения или сохранения документа Word |
| FormatReportNotes | 36 · 39 | .LineSpacing = 13 | Параметр построения, размещения или сохранения документа Word |
| ReportNotesOverflow | 49 · 52 | .PageWidth = wdApp.CentimetersToPoints(REPORT_NOTES_WIDTH_MM / 10) + 20 | Параметр построения, размещения или сохранения документа Word |
| ReportNotesOverflow | 50 · 53 | .PageHeight = wdApp.CentimetersToPoints(REPORT_NOTES_HEIGHT_MM / 10) + 20 | Параметр построения, размещения или сохранения документа Word |
| ReportNotesOverflow | 51 · 54 | .LeftMargin = 10 | Параметр построения, размещения или сохранения документа Word |
| ReportNotesOverflow | 52 · 55 | .RightMargin = 10 | Параметр построения, размещения или сохранения документа Word |
| ReportNotesOverflow | 53 · 56 | .TopMargin = 10 | Параметр построения, размещения или сохранения документа Word |
| ReportNotesOverflow | 54 · 57 | .BottomMargin = 10 | Параметр построения, размещения или сохранения документа Word |
| ReportNotesOverflow | 59 · 62 | ReportNotesOverflow = (measureDoc.ComputeStatistics(2) &gt; 1) | Параметр построения, размещения или сохранения документа Word |
| ReportNotesOverflow | 62 · 65 | If failureNumber &lt;&gt; 0 Then Err.Raise failureNumber, "ReportNotesOverflow", failureText | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modWordPagination

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| AddSpecCategorySeparators | 9 · 12 | ReDim spacerRows(1 To UBound(headingRows)) | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 10 · 13 | For r = 3 To UBound(headingRows) | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 13 · 16 | pageNo = SpecRowPage(tbl, headingRow - 1) | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 14 · 17 | If pageNo &gt; 0 And pageNo = SpecRowPage(tbl, headingRow) Then | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 19 · 22 | .HeightRule = 2 | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 20 · 23 | .Height = wdDoc.Application.CentimetersToPoints(0.8) | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 27 · 30 | added = added + 1 | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 38 · 41 | If added = 0 Then Exit Sub | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 43 · 46 | For i = added To 1 Step -1 | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 45 · 48 | If headingRow &gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 48 · 51 | spacerRows(i) = 0 | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 49 · 52 | For r = i + 1 To added | Параметр построения, размещения или сохранения документа Word |
| AddSpecCategorySeparators | 50 · 53 | If spacerRows(r) &gt; 0 Then spacerRows(r) = spacerRows(r) - 1 | Параметр построения, размещения или сохранения документа Word |
| IsSpecSeparatorOnPage | 62–63 · 65 | IsSpecSeparatorOnPage = (pageNo &gt; 0 And pageNo = SpecRowPage(tbl, spacerRow - 1) And pageNo = SpecRowPage(tbl, spacerRow + 1)) | Параметр построения, размещения или сохранения документа Word |
| SpecRowPage | 68 · 71 | Set marker = tbl.cell(r, 1).Range.Duplicate | Параметр построения, размещения или сохранения документа Word |
| SpecRowPage | 69 · 72 | marker.Collapse 1 | Параметр построения, размещения или сохранения документа Word |
| SpecRowPage | 70 · 73 | SpecRowPage = marker.Information(3) | Параметр построения, размещения или сохранения документа Word |
| ValidateVtPages | 76 · 79 | If tbl.NestingLevel = 1 Then | Параметр построения, размещения или сохранения документа Word |
| ValidateVtPages | 77 · 80 | sectionNo = sectionNo + 1 | Параметр построения, размещения или сохранения документа Word |
| ValidateVtPages | 81 · 84 | CheckVtRowPages rowCursor, rowItem.Range.Start, rowItem.Range.End - 2, sectionNo, rowItem.Index | Параметр построения, размещения или сохранения документа Word |
| CheckVtRowPages | 91 · 94 | firstPage = rowCursor.Information(3) | Параметр построения, размещения или сохранения документа Word |
| CheckVtRowPages | 93 · 96 | If firstPage &lt;&gt; rowCursor.Information(3) Then | Параметр построения, размещения или сохранения документа Word |
| CheckVtRowPages | 94 · 97 | If rowNo = 1 Then rowLabel = "паспорт" Else rowLabel = "позиция " & (rowNo - 1) | Параметр построения, размещения или сохранения документа Word |
| CheckVtRowPages | 95–96 · 98 | Err.Raise vbObjectError + 125, , "Участок " & sectionNo & ", " & rowLabel & ": строка не помещается целиком на странице ВТ." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| NormalizeReportEnd | 104 · 107 | If lastPara.InlineShapes.count &gt; 0 Or lastPara.Bookmarks.count &gt; 0 Or lastPara.Fields.count &gt; 0 Then Exit Sub | Параметр построения, размещения или сохранения документа Word |
| NormalizeReportEnd | 105 · 108 | For i = wdDoc.Paragraphs.count - 1 To 1 Step -1 | Параметр построения, размещения или сохранения документа Word |
| NormalizeReportEnd | 108 · 111 | If testPara.InlineShapes.count &gt; 0 Or testPara.Bookmarks.count &gt; 0 Or testPara.Fields.count &gt; 0 Then Exit For | Параметр построения, размещения или сохранения документа Word |
| NormalizeReportEnd | 116 · 119 | lastPara.Font.Size = 1 | Параметр построения, размещения или сохранения документа Word |
| NormalizeReportEnd | 118 · 121 | .SpaceBefore = 0 | Параметр построения, размещения или сохранения документа Word |
| NormalizeReportEnd | 119 · 122 | .SpaceAfter = 0 | Параметр построения, размещения или сохранения документа Word |
| NormalizeReportEnd | 120 · 123 | .LineSpacingRule = 4 | Параметр построения, размещения или сохранения документа Word |
| NormalizeReportEnd | 121 · 124 | .LineSpacing = 1 | Параметр построения, размещения или сохранения документа Word |

### modWordSignatures

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 4 · 7 | Private Const STAMP_SIGNATURE_SCALE As Double = 1.5 | Именованная константа реализации или контракта модуля |
| PrepareStampSignatures | 10 · 13 | Set fs = CreateObject("Scripting.FileSystemObject") | Параметр построения, размещения или сохранения документа Word |
| PrepareStampSignatures | 11 · 14 | Set signatures = CreateObject("Scripting.Dictionary") | Параметр построения, размещения или сохранения документа Word |
| PrepareStampSignatures | 12 · 15 | Set missing = CreateObject("Scripting.Dictionary") | Параметр построения, размещения или сохранения документа Word |
| PrepareStampSignatures | 13 · 16 | Set resolved = CreateObject("Scripting.Dictionary") | Параметр построения, размещения или сохранения документа Word |
| PrepareStampSignatures | 21 · 24 | For n = 0 To 5 | Параметр построения, размещения или сохранения документа Word |
| PrepareStampSignatures | 22 · 25 | surname = Trim$(CStr(stampSheet.Cells(6 + n, 3).Value2)) | Параметр построения, размещения или сохранения документа Word |
| PrepareStampSignatures | 23 · 26 | If Len(surname) &gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| PrepareStampSignatures | 26 · 29 | If Len(selectedPath) &gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| PrepareStampSignatures | 27 · 30 | signatures.Add "Штамп_" & names(n) & "_ф", selectedPath | Параметр построения, размещения или сохранения документа Word |
| PrepareStampSignatures | 34 · 37 | AddExportIssue "Нет выбранных изображений подписей", CStr(missingName) | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 45 · 48 | Set candidates = CreateObject("Scripting.Dictionary") | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 50 · 53 | tokens = Split(fs.GetBaseName(leaf), "_") | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 52 · 55 | If UBound(tokens) = 2 And ext = "png" Then | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 53 · 56 | isCandidate = (StrComp(CStr(tokens(1)), surname, vbTextCompare) = 0) | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 54 · 57 | ElseIf ext = "png" Or ext = "jpg" Or ext = "jpeg" Then | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 55 · 58 | isCandidate = (StrComp(fs.GetBaseName(leaf), surname, vbTextCompare) = 0) | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 61 · 64 | If candidates.count = 0 Then Exit Function | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 65 · 68 | bindingRow = .Cells(.Rows.count, 4).End(xlUp).row | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 66 · 69 | For Each searchCell In .Range(.Cells(2, 4), .Cells(Application.Max(2, bindingRow), 4)) | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 67 · 70 | If StrComp(CStr(searchCell.Value2), surname, vbTextCompare) = 0 Then | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 69 · 72 | previousFile = CStr(searchCell.Offset(0, 1).Value2) | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 78 · 81 | If candidates.count = 1 And Len(previousFile) = 0 Then | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 91 · 94 | If bindingCell Is Nothing Then Set bindingCell = Лист3.Cells(Application.Max(2, bindingRow + 1), 4) | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 92 · 95 | bindingCell.Resize(1, 2).NumberFormat = "@" | Параметр построения, размещения или сохранения документа Word |
| ResolveSignature | 94 · 97 | bindingCell.Offset(0, 1).Value2 = leaf | Параметр построения, размещения или сохранения документа Word |
| ReadableSignature | 98 · 101 | Dim unitNo As Integer, marker(0 To 3) As Byte | Параметр построения, размещения или сохранения документа Word |
| ReadableSignature | 102 · 105 | If LOF(unitNo) &gt; 4 Then | Параметр построения, размещения или сохранения документа Word |
| ReadableSignature | 104 · 107 | If ext = "png" Then | Параметр построения, размещения или сохранения документа Word |
| ReadableSignature | 105 · 108 | ReadableSignature = (marker(0) = &H89 And marker(1) = &H50 And marker(2) = &H4E And marker(3) = &H47) | Параметр построения, размещения или сохранения документа Word |
| ReadableSignature | 107 · 110 | ReadableSignature = (marker(0) = &HFF And marker(1) = &HD8 And marker(2) = &HFF) | Параметр построения, размещения или сохранения документа Word |
| InsertStampSignatures | 118 · 121 | If signatures.count = 0 Then Exit Sub | Параметр построения, размещения или сохранения документа Word |
| InsertStampSignatures | 122 · 125 | If sectionObj.Index = 1 Or Not footerObj.LinkToPrevious Then | Параметр построения, размещения или сохранения документа Word |
| InsertStampSignatures | 124 · 127 | If fieldObj.Type = 64 Then | Параметр построения, размещения или сохранения документа Word |
| InsertStampSignatures | 127 · 130 | If InStr(1, instruction, Chr$(34) & CStr(fieldKey) & Chr$(34), vbTextCompare) &gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 145 · 148 | Set surnameCell = surnameField.result.Cells(1) | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 149 · 152 | pictureName = "StampSignature_" & fieldKey | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 156 · 159 | heightLimit = 14.2 - signatureCell.TopPadding - signatureCell.BottomPadding | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 157 · 160 | If widthLimit &lt;= 0 Or heightLimit &lt;= 0 Then GoTo failed | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 159 · 162 | insertionPoint.Collapse 1 | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 163 · 166 | If picture.Width &lt;= 0 Or picture.Height &lt;= 0 Then GoTo failed | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 164 · 167 | picture.LockAspectRatio = -1 | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 172 · 175 | .WrapFormat.Type = 3 | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 175 · 178 | .RelativeHorizontalPosition = 3 | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 176 · 179 | .RelativeVerticalPosition = 3 | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 177 · 180 | .Left = -.Width / 2 | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 178 · 181 | .Top = (lineHeight - .Height) / 2 | Параметр построения, размещения или сохранения документа Word |
| InsertFooterSignature | 183 · 186 | AddExportIssue "Подписи не удалось разместить", fieldKey | Параметр построения, размещения или сохранения документа Word |
| StampSignatureFolder | 187 · 190 | StampSignatureFolder = ResolveProjectFolder(CStr(Лист3.Range("B3").Value2), "Подписи") | Параметр построения, размещения или сохранения документа Word |

### modWordSpec

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ExportSpecToWord | 15 · 18 | coeff = 1 + allowance.Percent / 100 | Параметр построения, размещения или сохранения документа Word |
| ExportStampOnlyToWord | 25 · 28 | RunExport n, t, c, False, 1# | Параметр построения, размещения или сохранения документа Word |
| RunExport | 34–36 · 37 | Private Sub RunExport(ByRef namesArr() As String, ByRef tagsArr() As String, ByVal cnt As Long, ByVal withTable As Boolean, Optional ByVal pipeCoeff As Double = 1#, Optional ByVal compactNames As Boolean = False) | Значение необязательного аргумента — контракт существующих вызовов |
| RunExport | 44 · 47 | mLog = "": mT = Timer: tAll = Timer | Параметр построения, размещения или сохранения документа Word |
| RunExport | 45 · 48 | mStep = "старт" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 48 · 51 | If Len(tplPath) = 0 Then | Параметр построения, размещения или сохранения документа Word |
| RunExport | 52 · 55 | Tick "проверка шаблона" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 60 · 63 | Tick "проверка подписей" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 63 · 66 | mStep = "сбор позиций" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 65 · 68 | Tick "сбор + суммирование" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 66 · 69 | If itemCnt &gt; 1 Then | Параметр построения, размещения или сохранения документа Word |
| RunExport | 67 · 70 | mStep = "сортировка" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 69 · 72 | Tick "сортировка" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 72 · 75 | Tick "расчёт АКЗ" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 75 · 78 | mStep = "шифр / имя файла" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 76 · 79 | cipher = TryGetNamedRangeText(namesArr, tagsArr, cnt, tagsArr(1)) | Параметр построения, размещения или сохранения документа Word |
| RunExport | 77 · 80 | outPath = OutFolder() & SafeFileName(cipher) & ".docx" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 79 · 82 | mStep = "запуск Word" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 81 · 84 | Tick "запуск Word" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 86 · 89 | mStep = "документ из шаблона" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 88 · 91 | Tick "открытие шаблона" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 90 · 93 | mStep = "переменные штампа + поля" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 93 · 96 | Tick "вставка подписей" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 95 · 98 | mStep = "поиск таблицы спецификации" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 98–99 · 101 | Err.Raise vbObjectError + 101, "RunExport", "Не найдена таблица спецификации (9 колонок с заголовком «Наименование»)." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RunExport | 103 · 106 | mStep = "заполнение таблицы" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 106 · 109 | Tick "таблица: строки + ячейки" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 108 · 111 | mStep = "нумерация позиций" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 111 · 114 | mStep = "оформление таблицы" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 113 · 116 | Tick "таблица: оформление" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 115 · 118 | mStep = "финальное обновление полей" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 117 · 120 | Tick "поля: финальное обновление" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 120 · 123 | mStep = "примечания и пагинация СО" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 121 · 124 | If withTable Then notesText = CStr(Лист6.Range("L2").Value2) | Параметр построения, размещения или сохранения документа Word |
| RunExport | 123 · 126 | notesOverflow = FillReportNotes(wdDoc, "SpecNotes", notesText) | Параметр построения, размещения или сохранения документа Word |
| RunExport | 128 · 131 | mStep = "возврат настроек Word" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 131 · 134 | mStep = "сохранение" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 133 · 136 | Tick "сохранение" | Параметр построения, размещения или сохранения документа Word |
| RunExport | 135–136 · 138 | mLog = mLog & "ИТОГО: " & Format$(Timer - tAll, "0.00") & " s" & vbCrLf & "Позиций: " & itemCnt | Параметр построения, размещения или сохранения документа Word |
| RunExport | 144 · 147 | If notesOverflow Then AddExportIssue "Переполнение примечаний", "Исходный текст сохранён на листе штампа СО." | Параметр построения, размещения или сохранения документа Word |
| RunExport | 146 · 149 | If Len(mLog) &gt; 0 Then MsgBox mLog, vbInformation, "Диагностика производительности" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| RunExport | 155 · 158 | mLog = mLog & "СБОЙ НА ШАГЕ: " & mStep | Параметр построения, размещения или сохранения документа Word |
| RunExport | 158 · 161 | MsgBox "Документ не сохранён." & vbCrLf & "Ошибка " & errNum & vbCrLf & "ШАГ: " & mStep & vbCrLf & vbCrLf & errDesc, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FindSpecTable | 167 · 170 | If tbl.NestingLevel = 1 Then | Параметр построения, размещения или сохранения документа Word |
| FindSpecTable | 168 · 171 | If tbl.Columns.count = 9 Then | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 179 · 182 | Dim sectionHasItems(1 To 7) As Boolean, headings() As Boolean | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 182 · 185 | For i = 1 To itemCnt | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 186 · 189 | For sectionIndex = 1 To 7 | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 187 · 190 | If sectionHasItems(sectionIndex) Then keep = keep + 1 | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 189 · 192 | If keep &lt; 1 Then keep = 1 | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 190 · 193 | ReDim headings(1 To keep) | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 195 · 198 | nRows = nRows + 1 | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 199 · 202 | Set rng = tbl.Rows(keep + 1).Range | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 206 · 209 | nRows = nRows - 1 | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 210 · 213 | rowIdx = 0 | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 211 · 214 | For sectionIndex = 1 To 7 | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 213 · 216 | rowIdx = rowIdx + 1 | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 215 · 218 | SetCell tbl, rowIdx, 2, SpecSectionLabel(sectionIndex) | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 216 · 219 | For i = 1 To itemCnt | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 218 · 221 | rowIdx = rowIdx + 1 | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 221 · 224 | SetCell tbl, rowIdx, 2, CompactSpecName(.NameText) | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 223 · 226 | SetCell tbl, rowIdx, 2, .NameText | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 225 · 228 | SetCell tbl, rowIdx, 3, .QuizSheet | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 226 · 229 | SetCell tbl, rowIdx, 6, .UnitText | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 227 · 230 | If .HasQty Then SetCell tbl, rowIdx, 7, FormatNumberClean(.QtySum) | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 228 · 231 | If .HasQty And .MassIsValid Then SetCell tbl, rowIdx, 8, .UnitMassText | Параметр построения, размещения или сохранения документа Word |
| FillWordSpecTable | 229 · 232 | SetCell tbl, rowIdx, 9, .NoteText | Параметр построения, размещения или сохранения документа Word |
| FormatSpecHeadings | 248 · 251 | .HeightRule = 2 | Параметр построения, размещения или сохранения документа Word |
| FormatSpecHeadings | 249 · 252 | .Height = wdApp.CentimetersToPoints(0.8) | Параметр построения, размещения или сохранения документа Word |
| FormatSpecHeadings | 250 · 253 | .Range.ParagraphFormat.Alignment = 1 | Параметр построения, размещения или сохранения документа Word |
| FormatSpecHeadings | 253 · 256 | With tbl.cell(r, 2).Range.Font | Параметр построения, размещения или сохранения документа Word |
| FormatSpecHeadings | 254 · 257 | .name = "Times New Roman" | Параметр построения, размещения или сохранения документа Word |
| FormatSpecHeadings | 255 · 258 | .Size = 11 | Параметр построения, размещения или сохранения документа Word |
| FormatSpecHeadings | 257 · 260 | .Underline = 1 | Параметр построения, размещения или сохранения документа Word |
| SetCell | 269 · 272 | clRng.MoveEnd 1, -1 | Параметр построения, размещения или сохранения документа Word |
| CompactSpecName | 275 · 278 | CompactSpecName = Replace(sourceText, vbLf, " ") | Параметр построения, размещения или сохранения документа Word |
| NumberSpecRows | 281 · 284 | If Not headingRows(r) And Len(Trim$(Replace(Replace(tbl.cell(r, 2).Range.Text, vbCr, ""), Chr$(7), ""))) &gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| NumberSpecRows | 282 · 285 | specNumber = specNumber + 1 | Параметр построения, размещения или сохранения документа Word |
| NumberSpecRows | 283 · 286 | SetCell tbl, r, 1, CStr(specNumber) | Параметр построения, размещения или сохранения документа Word |

### modWordStamp

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| BuildStampPairs | 10 · 13 | ReDim namesArr(1 To 1) | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 11 · 14 | ReDim tagsArr(1 To 1) | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 12 · 15 | cnt = 0 | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 14 · 17 | AddPair namesArr, tagsArr, cnt, "Штамп_Шифр", "[ШИФР]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 15 · 18 | AddPair namesArr, tagsArr, cnt, "Штамп_договор", "[Договор]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 16 · 19 | AddPair namesArr, tagsArr, cnt, "Штамп_объект", "[Объект]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 17 · 20 | AddPair namesArr, tagsArr, cnt, "Штамп_содержание", "[Содержание]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 18 · 21 | AddPair namesArr, tagsArr, cnt, "Штамп_стадия", "[Ст]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 19 · 22 | AddPair namesArr, tagsArr, cnt, "Штамп_организация", "[Организация]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 21 · 24 | AddPair namesArr, tagsArr, cnt, "Штамп_разраб", "[Разработал]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 22 · 25 | AddPair namesArr, tagsArr, cnt, "Штамп_пров", "[Проверил]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 23 · 26 | AddPair namesArr, tagsArr, cnt, "Штамп_глав_спец", "[Глав.спец.]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 24 · 27 | AddPair namesArr, tagsArr, cnt, "Штамп_нач_отд", "[Нач.отд.]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 25 · 28 | AddPair namesArr, tagsArr, cnt, "Штамп_н_контр", "[Н.контр.]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 26 · 29 | AddPair namesArr, tagsArr, cnt, "Штамп_гип", "[ГИП]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 28 · 31 | AddPair namesArr, tagsArr, cnt, "Штамп_разраб_ф", "[Разработал_]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 29 · 32 | AddPair namesArr, tagsArr, cnt, "Штамп_пров_ф", "[Проверил_]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 30 · 33 | AddPair namesArr, tagsArr, cnt, "Штамп_глав_спец_ф", "[Глав.спец._]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 31 · 34 | AddPair namesArr, tagsArr, cnt, "Штамп_нач_отд_ф", "[Нач.отд._]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 32 · 35 | AddPair namesArr, tagsArr, cnt, "Штамп_н_контр_ф", "[Н.контр._]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 33 · 36 | AddPair namesArr, tagsArr, cnt, "Штамп_гип_ф", "[ГИП_]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 35 · 38 | AddPair namesArr, tagsArr, cnt, "Штамп_д1", "[д1]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 36 · 39 | AddPair namesArr, tagsArr, cnt, "Штамп_д2", "[д2]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 37 · 40 | AddPair namesArr, tagsArr, cnt, "Штамп_д3", "[д3]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 38 · 41 | AddPair namesArr, tagsArr, cnt, "Штамп_д4", "[д4]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 39 · 42 | AddPair namesArr, tagsArr, cnt, "Штамп_д5", "[д5]" | Параметр построения, размещения или сохранения документа Word |
| BuildStampPairs | 40 · 43 | AddPair namesArr, tagsArr, cnt, "Штамп_д6", "[д6]" | Параметр построения, размещения или сохранения документа Word |
| ApplyStampTagsToWord | 45–47 · 48 | Public Sub ApplyStampTagsToWord(ByVal wdDoc As Object, ByRef namesArr() As String, ByRef tagsArr() As String, ByVal cnt As Long, Optional ByVal sheetNamePrefix As String = "") | Значение необязательного аргумента — контракт существующих вызовов |
| ApplyStampTagsToWord | 51 · 54 | For i = 1 To cnt | Параметр построения, размещения или сохранения документа Word |
| ApplyStampTagsToWord | 52 · 55 | If Len(namesArr(i)) &gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| ApplyStampTagsToWord | 54 · 57 | If Len(sheetNamePrefix) &gt; 0 Then rangeName = sheetNamePrefix & Mid$(rangeName, Len("Штамп_") + 1) | Параметр построения, размещения или сохранения документа Word |
| ApplyStampTagsToWord | 57 · 60 | nSet = nSet + 1 | Параметр построения, размещения или сохранения документа Word |
| ApplyStampTagsToWord | 59 · 62 | SetDocVar wdDoc, namesArr(i), "" | Параметр построения, размещения или сохранения документа Word |
| ApplyStampTagsToWord | 60 · 63 | nMiss = nMiss + 1 | Параметр построения, размещения или сохранения документа Word |
| ApplyStampTagsToWord | 61 · 64 | miss = miss & namesArr(i) & " " | Параметр построения, размещения или сохранения документа Word |
| ApplyStampTagsToWord | 68–69 · 71 | Tick "штамп: переменных " & nSet & "; полей тело/колонтитулы/фигуры " & mFldDoc & "/" & mFldHF & "/" & mFldShp | Параметр построения, размещения или сохранения документа Word |
| ApplyStampTagsToWord | 70 · 73 | If nMiss &gt; 0 Then Tick "штамп: НЕТ диапазонов (" & nMiss & "): " & miss | Параметр построения, размещения или сохранения документа Word |
| SetDocVar | 74 · 77 | val = Replace(val, vbLf, Chr(11)) | Параметр построения, размещения или сохранения документа Word |
| SetDocVar | 75 · 78 | If Len(val) = 0 Then val = ChrW(160) | Параметр построения, размещения или сохранения документа Word |
| SetDocVar | 78 · 81 | If Err.Number &lt;&gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| UpdateFieldsEverywhere | 87 · 90 | mFldDoc = 0: mFldHF = 0: mFldShp = 0 | Параметр построения, размещения или сохранения документа Word |
| UpdateFieldsEverywhere | 92 · 95 | UpdHF sec.headers(2) | Параметр построения, размещения или сохранения документа Word |
| UpdateFieldsEverywhere | 93 · 96 | UpdHF sec.headers(1) | Параметр построения, размещения или сохранения документа Word |
| UpdateFieldsEverywhere | 94 · 97 | UpdHF sec.headers(3) | Параметр построения, размещения или сохранения документа Word |
| UpdateFieldsEverywhere | 95 · 98 | UpdHF sec.Footers(2) | Параметр построения, размещения или сохранения документа Word |
| UpdateFieldsEverywhere | 96 · 99 | UpdHF sec.Footers(1) | Параметр построения, размещения или сохранения документа Word |
| UpdateFieldsEverywhere | 97 · 100 | UpdHF sec.Footers(3) | Параметр построения, размещения или сохранения документа Word |
| UpdShape | 120 · 123 | If shp.Type = 6 Then | Параметр построения, размещения или сохранения документа Word |
| AddPair | 139 · 142 | cnt = cnt + 1 | Параметр построения, размещения или сохранения документа Word |
| AddPair | 141 · 144 | ReDim Preserve namesArr(1 To cnt + 16) | Параметр построения, размещения или сохранения документа Word |
| AddPair | 142 · 145 | ReDim Preserve tagsArr(1 To cnt + 16) | Параметр построения, размещения или сохранения документа Word |
| TryReadRangeText | 152 · 155 | outText = "" | Параметр построения, размещения или сохранения документа Word |
| TryReadRangeText | 158 · 161 | outText = Trim$(CStr(rng.Cells(1, 1).Text)) | Параметр построения, размещения или сохранения документа Word |
| TryReadRangeText | 159 · 162 | If Err.Number &lt;&gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| TryGetNamedRangeText | 170 · 173 | For i = 1 To cnt | Параметр построения, размещения или сохранения документа Word |
| ВыбратьВыходнойДокумент | 181–182 · 184 | Select Case Trim$(InputBox("1 — спецификация (СО)" & vbCrLf & "2 — ведомость трубопроводов (ВТ)", "Выходной документ")) | Параметр построения, размещения или сохранения документа Word |
| ВыбратьВыходнойДокумент | 186 · 189 | Case Else: MsgBox "Введите 1 для СО или 2 для ВТ.", vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |

### modWordVt

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| Объявления | 5 · 8 | Private Const VT_TEMPLATE_NAME As String = "Шаблон.ВТ.dotx" | Именованная константа реализации или контракта модуля |
| Объявления | 6 · 9 | Private Const VT_WORD_NS As String = "http://schemas.openxmlformats.org/wordprocessingml/2006/main" | Именованная константа реализации или контракта модуля |
| ExportVtToWord | 15 · 18 | started = Timer: mLog = "": mT = started: mStep = "проверка шаблона и шифра" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 19 · 22 | If Len(templateFile) = 0 Then Err.Raise vbObjectError + 120, , problem | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ExportVtToWord | 20 · 23 | If Not TryReadRangeText("Штамп_ВТ_Шифр", cipher) Or Len(cipher) = 0 Then | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 21 · 24 | Err.Raise vbObjectError + 121, , "Заполните шифр на листе «Штамп ВТ для Word»." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ExportVtToWord | 23 · 26 | outPath = OutFolder() & SafeFileName(cipher) & ".docx" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 25 · 28 | mStep = "проверка подписей" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 33 · 36 | mStep = "запуск Word" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 38 · 41 | mStep = "открытие шаблона" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 41 · 44 | mStep = "сбор позиций и построение таблиц" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 45 · 48 | mStep = "штамп и подписи" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 47 · 50 | ApplyStampTagsToWord wdDoc, namesArr, tagsArr, cnt, "Штамп_ВТ_" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 50 · 53 | mStep = "примечания и пагинация ВТ" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 51 · 54 | notesOverflow = FillReportNotes(wdDoc, "VtNotes", CStr(Лист7.Range("L2").Value2)) | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 55 · 58 | mStep = "проверка целостности строк" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 58 · 61 | mStep = "финальное обновление полей и сохранение" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 64 · 67 | mLog = mLog & "ИТОГО: " & Format$(Timer - started, "0.00") & " s" | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 70 · 73 | If notesOverflow Then AddExportIssue "Переполнение примечаний", "Исходный текст сохранён на листе штампа ВТ." | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 72 · 75 | If Len(mLog) &gt; 0 Then MsgBox mLog, vbInformation, "Диагностика производительности" | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ExportVtToWord | 80 · 83 | mLog = mLog & "СБОЙ НА ШАГЕ: " & mStep | Параметр построения, размещения или сохранения документа Word |
| ExportVtToWord | 82 · 85 | MsgBox "ВТ не сохранена." & vbCrLf & errorText, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BuildVtBody | 92 · 95 | Set package = CreateObject("MSXML2.DOMDocument.6.0") | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 95 · 98 | package.SetProperty "SelectionNamespaces", "xmlns:w='" & VT_WORD_NS & "'" | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 97 · 100 | Err.Raise vbObjectError + 122, , "Не удалось прочитать структуру шаблона ВТ." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BuildVtBody | 99 · 102 | Set body = package.SelectSingleNode("//w:document/w:body") | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 100 · 103 | Set model = body.SelectSingleNode("w:tbl") | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 101 · 104 | If model Is Nothing Then Err.Raise vbObjectError + 122, , "В шаблоне ВТ нет таблицы." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BuildVtBody | 103 · 106 | Set firstItemRow = model.SelectSingleNode("w:tr[2]") | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 104 · 107 | Set itemRow = model.SelectSingleNode("w:tr[3]") | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 106 · 109 | Err.Raise vbObjectError + 122, , "В шаблоне ВТ нужны первая и рядовая строки элементов." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BuildVtBody | 110 · 113 | For Each node In model.SelectNodes("w:tr[position() &gt; 1]") | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 120 · 123 | For s = 1 To LastUsedRow() | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 121 · 124 | If CStr(ws.Cells(s, MARKCOL).Value2) = "SEC" Then | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 123 · 126 | h = s + 4 | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 124 · 127 | If CStr(ws.Cells(h, MARKCOL).Value2) = "HDR" Then | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 125 · 128 | If sectionsMade &gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 126 · 129 | Set separator = VtElement(package, "p") | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 127 · 130 | Set node = VtElement(package, "pPr") | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 128 · 131 | node.appendChild VtElement(package, "pageBreakBefore") | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 129 · 132 | node.appendChild VtElement(package, "keepNext") | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 130 · 133 | VtProperty package, node, "spacing", "before", "0" | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 131 · 134 | node.LastChild.setAttribute "w:after", "0" | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 132 · 135 | node.LastChild.setAttribute "w:line", "20" | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 133 · 136 | node.LastChild.setAttribute "w:lineRule", "exact" | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 139 · 142 | FillVtPassport package, tableNode, ws, s, itemCount &gt; 0 | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 140 · 143 | For i = 1 To itemCount | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 141 · 144 | If i = 1 Then | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 146 · 149 | Set rowNodes = node.SelectNodes("w:tc") | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 151 · 154 | If compactNames Then values(1) = CompactSpecName(CStr(values(1))) | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 152 · 155 | For j = 0 To 7 | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 158 · 161 | sectionsMade = sectionsMade + 1 | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 163 · 166 | If sectionsMade = 0 Then Err.Raise vbObjectError + 123, , "В книге нет монтажных участков." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| BuildVtBody | 166 · 169 | wdDoc.Tables(1).Delete | Параметр построения, размещения или сохранения документа Word |
| BuildVtBody | 167 · 170 | wdDoc.Range(0, 0).InsertXML package.XML | Параметр построения, размещения или сохранения документа Word |
| FormatVtItemRow | 173 · 176 | Set props = itemNode.SelectSingleNode("w:trPr") | Параметр построения, размещения или сохранения документа Word |
| FormatVtItemRow | 174 · 177 | For Each entry In props.SelectNodes("w:cantSplit&#124;w:trHeight") | Параметр построения, размещения или сохранения документа Word |
| FormatVtItemRow | 177 · 180 | props.InsertBefore VtElement(package, "cantSplit"), props.FirstChild | Параметр построения, размещения или сохранения документа Word |
| FormatVtItemRow | 178 · 181 | VtProperty package, props, "trHeight", "val", CStr(454) | Параметр построения, размещения или сохранения документа Word |
| FormatVtItemRow | 179 · 182 | props.LastChild.setAttribute "w:hRule", "atLeast" | Параметр построения, размещения или сохранения документа Word |
| VtElement | 183 · 186 | Set VtElement = package.createNode(1, "w:" & localName, VT_WORD_NS) | Параметр построения, размещения или сохранения документа Word |
| VtProperty | 190 · 193 | node.setAttribute "w:" & key, fieldValue | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 197 · 200 | Set para = cellNode.SelectSingleNode("w:p") | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 198 · 201 | Set runFormatting = para.SelectSingleNode(".//w:rPr") | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 199 · 202 | For Each node In para.SelectNodes("*[not(self::w:pPr)]") | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 202 · 205 | Set run = VtElement(package, "r") | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 204 · 207 | Set runFormatting = VtElement(package, "rPr") | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 209 · 212 | For Each node In runFormatting.SelectNodes("w:rFonts &#124; w:sz &#124; w:szCs") | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 212 · 215 | Set fonts = VtElement(package, "rFonts") | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 213 · 216 | fonts.setAttribute "w:ascii", "Times New Roman" | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 214 · 217 | fonts.setAttribute "w:hAnsi", "Times New Roman" | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 215 · 218 | fonts.setAttribute "w:cs", "Times New Roman" | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 217 · 220 | VtProperty package, runFormatting, "sz", "val", "22" | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 218 · 221 | VtProperty package, runFormatting, "szCs", "val", "22" | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 221 · 224 | If Len(fieldValue) &gt; 0 Then | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 223 · 226 | If i &gt; LBound(lines) Then run.appendChild VtElement(package, "br") | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 224 · 227 | Set node = VtElement(package, "t") | Параметр построения, размещения или сохранения документа Word |
| SetVtCell | 225 · 228 | node.setAttribute "xml:space", "preserve" | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 238 · 241 | klass = ReadColStr(ws, s + 1, SVC_FIRST) | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 239 · 242 | groupCode = ReadColStr(ws, s + 2, SVC_FIRST) | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 251 · 254 | Set passport = tableNode.SelectSingleNode("w:tr[1]/w:tc/w:tbl") | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 252 · 255 | If passport Is Nothing Then Err.Raise vbObjectError + 124, , "В образце ВТ отсутствует вложенный паспорт участка." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FillVtPassport | 253 · 256 | For Each cellNode In passport.SelectNodes("w:tr/w:tc") | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 254 · 257 | txt = "" | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 255 · 258 | For Each node In cellNode.SelectNodes(".//w:t") | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 259 · 262 | If txt = "[ВТ_" & tags(i) & "]" Then | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 261 · 264 | replaced = replaced + 1 | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 266 · 269 | If replaced &lt;&gt; 19 Then Err.Raise vbObjectError + 124, , "Во вложенном паспорте ВТ ожидается 19 тегов." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| FillVtPassport | 269 · 272 | For Each para In tableNode.SelectNodes("w:tr[1]//w:p") | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 270 · 273 | Set props = para.SelectSingleNode("w:pPr") | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 272 · 275 | Set props = VtElement(package, "pPr") | Параметр построения, размещения или сохранения документа Word |
| FillVtPassport | 275–276 · 278 | If props.SelectSingleNode("w:keepNext") Is Nothing Then props.InsertBefore VtElement(package, "keepNext"), props.FirstChild | Параметр построения, размещения или сохранения документа Word |
| VtCategory | 285 · 288 | VtCategory = Mid$(shown, Len(prefix & separator) + 1) | Параметр построения, размещения или сохранения документа Word |
| VtNumber | 294 · 297 | If Len(Trim$(VtNumber)) = 0 Then Exit Function | Параметр построения, размещения или сохранения документа Word |
| VtNumber | 297 · 300 | If InStr(numericText, ",") &gt; 0 And InStr(numericText, ".") &gt; 0 Then Exit Function | Параметр построения, размещения или сохранения документа Word |
| VtNumber | 298 · 301 | numericText = Replace(Replace(numericText, ",", "."), ".", Mid$(CStr(0.5), 2, 1)) | Параметр построения, размещения или сохранения документа Word |
| VtNumber | 301 · 304 | VtNumber = Replace(CStr(Application.WorksheetFunction.Round(CDbl(numericText), 2)), ".", ",") | Параметр построения, размещения или сохранения документа Word |

### modWorkData

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| LengthsOfPosition | 20 · 23 | code = UCase$(Trim$(CStr(ws.Cells(r, col("Тип")).Value2))) | Операция реализации — см. условие и назначение процедуры |
| LengthsOfPosition | 23 · 26 | quantity = PositiveCellValue(ws.Cells(r, col("Кол-во")).Value2) | Операция реализации — см. условие и назначение процедуры |
| LengthsOfPosition | 25 · 28 | storedMm = PositiveNumber(ws.Cells(r, col("Длина")).Value2) | Операция реализации — см. условие и назначение процедуры |
| LengthsOfPosition | 26 · 29 | dn = PositiveNumber(ws.Cells(r, col("DN")).Value2) | Операция реализации — см. условие и назначение процедуры |
| LengthsOfPosition | 27 · 30 | pn = PositiveNumber(ws.Cells(r, col("PN")).Value2) | Операция реализации — см. условие и назначение процедуры |
| LengthsOfPosition | 31 · 34 | If Trim$(CStr(ws.Cells(r, col("Ед.изм.")).Value2)) &lt;&gt; "м" Then Err.Raise vbObjectError + 160, , "Строка " & r & ": длина трубы должна быть в метрах." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| LengthsOfPosition | 32 · 35 | sizeMm = 1000# | Операция реализации — см. условие и назначение процедуры |
| LengthsOfPosition | 45 · 48 | dimRow = CatalogKeyRow(CStr(ws.Cells(r, col("КлючБазы")).Value2), 6) | Операция реализации — см. условие и назначение процедуры |
| LengthsOfPosition | 51–52 · 54 | sizeMm = FlangeLengthMm(dn, pn, CStr(ws.Cells(r, col("ТипФ")).Value2), CStr(ws.Cells(r, col("УплПов")).Value2), PositiveNumber(ws.Cells(r, col("Ряд")).Value2)) | Операция реализации — см. условие и назначение процедуры |
| LengthsOfPosition | 56 · 59 | dimRow = CatalogKeyRow(CStr(ws.Cells(r, col("КлючБазы")).Value2), 6) | Операция реализации — см. условие и назначение процедуры |
| LengthsOfPosition | 60 · 63 | blindSurface = Trim$(CStr(ws.Cells(r, col("УплПов")).Value2)) | Операция реализации — см. условие и назначение процедуры |
| LengthsOfPosition | 62 · 65 | dimRow = BlindFlRow(dn, pn, blindSurface, CLng(PositiveNumber(ws.Cells(r, col("Ряд")).Value2))) | Операция реализации — см. условие и назначение процедуры |
| LengthsOfPosition | 65–66 · 68 | If sizeMm &lt;= 0 Then Err.Raise vbObjectError + 165, , "Строка " & r & ": в tBlindsFl нет длины для сохранённой комбинации DN, PN, ряда и поверхности." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| LengthsOfPosition | 84 · 87 | If sizeMm &lt;= 0 Then Err.Raise vbObjectError + 161, , "Строка " & r & ": не найдена строительная длина для " & code & "." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| SectionConstructionLengths | 101 · 104 | workM = 0 | Операция реализации — см. условие и назначение процедуры |
| SectionConstructionLengths | 102 · 105 | testM = 0 | Операция реализации — см. условие и назначение процедуры |
| SectionConstructionLengths | 104 · 107 | h = s + 4 | Операция реализации — см. условие и назначение процедуры |
| ElbowLengthMm | 117 · 120 | angle = PositiveNumber(ws.Cells(r, col("Угол")).Value2) | Операция реализации — см. условие и назначение процедуры |
| CatalogKeyRow | 123 · 126 | If Len(keyText) = 0 Then Exit Function | Параметр обработки, записи или диагностики в указанной процедуре |
| FlangeLengthMm | 136 · 139 | UseBase "FLANGE" | Операция реализации — см. условие и назначение процедуры |
| ValveAccessoriesMm | 151 · 154 | parts = Split(params, "&#124;") | Операция реализации — см. условие и назначение процедуры |
| ValveAccessoriesMm | 152 · 155 | If UBound(parts) &lt; 17 Then Err.Raise vbObjectError + 162, , "Строка " & r & ": не сохранена монтажная комплектность арматуры." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ValveAccessoriesMm | 153 · 156 | flangeType = "11" | Операция реализации — см. условие и назначение процедуры |
| ValveAccessoriesMm | 155 · 158 | surfaceCode = IIf(Left$(parts(6), 1) = "E", "E", "B") | Операция реализации — см. условие и назначение процедуры |
| ValveAccessoriesMm | 156 · 159 | flangeCount = IIf(parts(10) = "1", 1, 2) | Операция реализации — см. условие и назначение процедуры |
| ValveAccessoriesMm | 157 · 160 | ownMm = FlangeLengthMm(dn, pn, flangeType, surfaceCode, 1) | Операция реализации — см. условие и назначение процедуры |
| ValveAccessoriesMm | 158 · 161 | If ownMm &lt;= 0 Then Err.Raise vbObjectError + 163, , "Строка " & r & ": не найдена длина ответного фланца " & flangeType & ", DN " & dn & ", PN " & pn & "." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ValveAccessoriesMm | 163 · 166 | assemblyBlindSurface = "B" | Операция реализации — см. условие и назначение процедуры |
| ValveAccessoriesMm | 172 · 175 | ownMm = 0 | Операция реализации — см. условие и назначение процедуры |
| ValveAccessoriesMm | 174–175 · 177 | If ownMm &lt;= 0 Then Err.Raise vbObjectError + 165, , "Строка " & r & ": не найдена длина комплектной фланцевой заглушки " & assemblyBlindSurface & "." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ValveAccessoriesMm | 181 · 184 | Err.Raise vbObjectError + 164, , "Строка " & r & ": неизвестно исполнение межфланцевой заглушки." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| ValveAccessoriesMm | 183 · 186 | dimRow = BlindIntRow(1, dn, pn, (parts(8) = BlindIntExecBase(True))) | Операция реализации — см. условие и назначение процедуры |
| ValveAccessoriesMm | 184 · 187 | ownMm = 0 | Операция реализации — см. условие и назначение процедуры |
| ValveAccessoriesMm | 186 · 189 | If ownMm &lt;= 0 Then Err.Raise vbObjectError + 164, , "Строка " & r & ": не найдена длина межфланцевой заглушки." | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| WeldGroups | 201 · 204 | reason = "" | Операция реализации — см. условие и назначение процедуры |
| WeldGroups | 204 · 207 | reason = "количества должны быть целыми неотрицательными числами" | Операция реализации — см. условие и назначение процедуры |
| WeldGroups | 206 · 209 | reason = "угловых больше общего количества" | Операция реализации — см. условие и назначение процедуры |
| WeldGroups | 208 · 211 | reason = "гарантийных неугловых больше всех неугловых" | Операция реализации — см. условие и назначение процедуры |
| WeldGroups | 210 · 213 | reason = "гарантийных угловых больше всех угловых" | Операция реализации — см. условие и назначение процедуры |
| ReadWeldCount | 222 · 225 | ReadWeldCount = (output &gt;= 0 And output = Fix(output)) | Операция реализации — см. условие и назначение процедуры |

### Лист1

| Процедура | Строка VBA · выгрузки | Текущее значение и условие применения | Назначение |
|---|---|---|---|
| ColNoSafe | 9 · 12 | If Err.Number &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| ColNoSafe | 11 · 14 | ColNoSafe = 0 | Операция реализации — см. условие и назначение процедуры |
| HdrFast | 19 · 22 | If r &lt; 1 Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| HdrFast | 20 · 23 | For i = r To 1 Step -1 | Операция реализации — см. условие и назначение процедуры |
| HdrFast | 21 · 24 | m = UCase$(Trim$(CStr(aMark(i, 1)))) | Операция реализации — см. условие и назначение процедуры |
| HdrFast | 22 · 25 | If m = "HDR" Then | Операция реализации — см. условие и назначение процедуры |
| HdrFast | 25 · 28 | ElseIf m = "SEC" Or m = "GAP" Then | Операция реализации — см. условие и назначение процедуры |
| TouchesDemolitionPassport | 36 · 39 | If markers(s, 1) = "SEC" Then | Операция реализации — см. условие и назначение процедуры |
| TouchesDemolitionPassport | 37 · 40 | Set blocked = Me.Range(Me.Cells(s, 1), Me.Cells(s + 3, SEC_LAST)) | Операция реализации — см. условие и назначение процедуры |
| TouchesDemolitionPassport | 41 · 44 | Set allowed = Union(Me.Cells(s + 3, 2), Me.Cells(s + 3, 8).MergeArea) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 59 · 62 | If FirstHdr() = 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 60 · 63 | If CStr(Cells(target.row, MARKCOL).value) = "GAP" Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 63 · 66 | If s &gt; 0 And target.Column &lt;= 10 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 65 · 68 | frmSection.ShowFor target.Cells(1, 1) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 69 · 72 | If target.Column &lt;&gt; col("Наименование") Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 71 · 74 | If h = 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 73 · 76 | k = CStr(Cells(target.row, col("Тип")).value) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 74 · 77 | If Len(LocalNonstandardType(Me, target.row)) &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 76 · 79 | ElseIf Len(k) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 77 · 80 | PickAndOpen target.Cells(1, 1) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 79 · 82 | OpenByType k, target.Cells(1, 1) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeDoubleClick | 82 · 85 | If Err.Number &lt;&gt; 0 Then MsgBox "Ошибка: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Worksheet_Change | 95 · 98 | If FirstHdr() = 0 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 100 · 103 | If lastR &lt; 1 Then Exit Sub | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 103 · 106 | Set rng = Intersect(target, Me.Range(Me.Rows(1), Me.Rows(lastR + 1))) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 107 · 110 | aMark = Me.Range(Me.Cells(1, MARKCOL), Me.Cells(lastR + 1, MARKCOL)).value | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 111 · 114 | MsgBox "Для демонтируемого участка доступны только изоляция и высота.", vbInformation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Worksheet_Change | 116 · 119 | Set rng = Intersect(rng, Me.Range(Me.Cells(1, 1), Me.Cells(lastR + 1, lastServiceColumn))) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 118 · 121 | ReDim formatFlags(1 To lastR + 1) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 119–120 · 122 | Set formatCells = Intersect(rng, Union(Me.Columns("A:J"), Me.Columns("L:O"), Me.Range(Me.Columns(SVC_FIRST), Me.Columns(lastServiceColumn)))) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 122 · 125 | firstChanged = lastR + 1 | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 125–126 · 128 | If changedArea.row + changedArea.Rows.count - 1 &gt; lastChanged Then lastChanged = changedArea.row + changedArea.Rows.count - 1 | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 127 · 130 | For r = changedArea.row To changedArea.row + changedArea.Rows.count - 1 | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 134 · 137 | cB = col("Наименование") | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 135 · 138 | cQ = ColNoSafe("Опросной лист") | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 136 · 139 | If cQ = 0 Then cQ = ColNoSafe("Опросный лист") | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 137 · 140 | cU = ColNoSafe("Ед.изм.") | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 138 · 141 | cm = ColNoSafe("Масса 1 ед") | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 139 · 142 | cN = ColNoSafe("Примечание") | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 141 · 144 | Set blk = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 142 · 145 | Set dupBlk = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 143 · 146 | Set tempChangedRows = CreateObject("Scripting.Dictionary") | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 149 · 152 | If cell.Column = 5 Or cell.Column = 7 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 151 · 154 | If s &gt; 0 And cell.row = s + 2 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 152 · 155 | If Trim$(CStr(cell.value)) = "(не проводить)" Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 154 · 157 | If cell.Column = 5 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 155 · 158 | Cells(s + 3, 5).ClearContents | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 156 · 159 | Cells(s + 3, 6).ClearContents | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 158 · 161 | Cells(s + 3, 7).ClearContents | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 166 · 169 | If cell.Column &gt;= 5 And cell.Column &lt;= 7 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 168 · 171 | If s &gt; 0 And cell.row = s + 3 And VarType(cell.Value2) = vbEmpty Then SetTestFormulas s | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 172 · 175 | If cell.Column = 9 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 174 · 177 | If s &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 177–178 · 180 | If SectionIsVacuum(s) &lt;&gt; (CStr(Cells(s + 2, 3).Value2) = "Рабочее разрежение, МПа:") Then SetTestFormulas s, True | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 180 · 183 | Case s + 1: modCategory.SetClassGOST s, CStr(cell.value) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 181 · 184 | Case s + 2: modCategory.SetClassTRTS s, CStr(cell.value) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 187 · 190 | If cell.Column = 4 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 189 · 192 | If s &gt; 0 And cell.row &lt;= s + 3 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 195 · 198 | If cell.Column = 8 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 197 · 200 | If s &gt; 0 And cell.row = s + 3 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 199 · 202 | h = s + 4 | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 207 · 210 | If s &gt; 0 And (cell.row = s + 1 Or cell.row = s + 2) Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 216 · 219 | If h &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 217 · 220 | If Len(Trim$(CStr(cell.value))) = 0 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 220 · 223 | Cells(r, col("№ввода")).ClearContents | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 222 · 225 | Cells(r, col("№ввода")).Value2 = NextInputNo() | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 237 · 240 | If h &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 263 · 266 | If formatFlags(r) Then formatFlags(r) = (HdrFast(aMark, r) &gt; 0) | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 265 · 268 | If firstPosition = 0 Then firstPosition = r | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 267 · 270 | ElseIf firstPosition &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 269 · 272 | firstPosition = 0 | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 272 · 275 | If firstPosition &gt; 0 Then FormatPositionRows firstPosition, lastPosition | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 278 · 281 | If Err.Number &lt;&gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_Change | 279 · 282 | If Err.Number &lt;&gt; vbObjectError + 20 And Err.Number &lt;&gt; vbObjectError + 21 Then | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Worksheet_Change | 280 · 283 | MsgBox "Ошибка обработки изменения: " & Err.Description, vbExclamation | Идентификатор интерфейса, техническое состояние или сообщение обработчика |
| Worksheet_BeforeRightClick | 294 · 297 | If m = "GAP" Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeRightClick | 295 · 298 | z = "GAP" | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeRightClick | 296 · 299 | ElseIf s &gt; 0 And h = 0 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeRightClick | 297 · 300 | z = "SEC" | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeRightClick | 298 · 301 | ElseIf h &gt; 0 And r = h Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeRightClick | 299 · 302 | z = "HDR" | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeRightClick | 300 · 303 | ElseIf h &gt; 0 Then | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeRightClick | 301 · 304 | z = "POS" | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeRightClick | 303 · 306 | z = "FREE" | Операция реализации — см. условие и назначение процедуры |
| Worksheet_BeforeRightClick | 306 · 309 | If z = "POS" Then ts = modLayoutHighlight.СостояниеВнеБазы(r) | Операция реализации — см. условие и назначение процедуры |
| IsCopiedCheckValve | 320–322 · 323 | IsCopiedCheckValve = Not Intersect(changed, Me.Cells(r, col("ПарамАрм"))) Is Nothing And Not Intersect(changed, Me.Cells(r, col("Тип"))) Is Nothing And Not Intersect(changed, Me.Cells(r, col("Масса 1 ед"))) Is Nothing | Операция реализации — см. условие и назначение процедуры |
| HasCopiedCanonicalValve | 329 · 332 | If Not IsValveType(CStr(Me.Cells(r, col("Тип")).Value2)) Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| HasCopiedCanonicalValve | 331 · 334 | If Intersect(changed, Me.Cells(r, col("Тип"))) Is Nothing Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| HasCopiedCanonicalValve | 332 · 335 | If Intersect(changed, Me.Cells(r, col("ПарамАрм"))) Is Nothing Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| HasCopiedCanonicalValve | 333 · 336 | If Intersect(changed, Me.Cells(r, col("Масса 1 ед"))) Is Nothing Then Exit Function | Операция реализации — см. условие и назначение процедуры |
| HasCopiedCanonicalValve | 334 · 337 | HasCopiedCanonicalValve = Len(CStr(Me.Cells(r, VALVE_CANONICAL_COL).Value2)) &gt; 0 | Операция реализации — см. условие и назначение процедуры |

## Охват

Число записей приведено по компонентам, включая формы и модули листов с нулевым числом подходящих выражений.

- frmBlindFl — 25
- frmBlindInt — 22
- frmBoss — 20
- frmCap — 19
- frmElbow — 25
- frmExportPick — 5
- frmExportResult — 10
- frmFlange — 30
- frmNonstandard — 14
- frmPipe — 29
- frmPipeAllowance — 16
- frmSection — 91
- frmSettings — 25
- frmSpecFormat — 4
- frmSupportHB — 22
- frmSupportKH — 28
- frmSupportKP — 26
- frmSupportTO — 23
- frmSupportVP — 24
- frmTee — 38
- frmTrans — 28
- frmTypePick — 52
- frmValve — 142
- frmValveM — 86
- modAKZ — 50
- modAKZConfig — 32
- modBuilder — 565
- modCategory — 154
- modDB — 154
- modEngine — 60
- modEngineBosses — 32
- modEngineFittings — 161
- modEngineFlanges — 100
- modEngineLists — 43
- modEnginePipes — 35
- modEngineSupports — 39
- modEngineValves — 187
- modExporter — 67
- modExportResult — 34
- modExportText — 33
- modLayout — 62
- modLayoutFormat — 88
- modLayoutHighlight — 93
- modLayoutPositions — 75
- modLayoutPressure — 43
- modLayoutSections — 142
- modLayoutValveDisplay — 12
- modLayoutWelds — 66
- modMenu — 74
- modPaint — 65
- modRecognize — 316
- modReportData — 96
- modSettings — 21
- modSort — 150
- modStampSync — 17
- modTemp — 133
- modTestPressure — 106
- modValveMass — 129
- modWordCore — 51
- modWordNotes — 26
- modWordPagination — 32
- modWordSignatures — 50
- modWordSpec — 80
- modWordStamp — 59
- modWordVt — 100
- modWorkData — 85
- Лист1 — 92
- Лист2 — 0
- Лист3 — 0
- Лист4 — 0
- Лист6 — 0
- Лист7 — 0
- Лист8 — 0
- ЭтаКнига — 0
