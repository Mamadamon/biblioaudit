Attribute VB_Name = "modBiblioAudit"
'==============================================================================
' BiblioAudit - ayдит цитирования по ГОСТ
'------------------------------------------------------------------------------
' Двусторонняя сверка внутритекстовых ссылок [1], [1, 4, 8], [3-12]
' со списком литературы:
'     список -> текст   : мёртвые источники
'     текст  -> список   : фантомные ссылки
'
' Совместимость: Word 97 / 2000 / XP / 2003 / 2007 / 2010 / 2013 / 2016 / 2019
'                / 2021 / 365.
'
' Внешних ссылок не требует. Намеренно не используются функции, отсутствующие
' в VBA5 (Word 97): Split, Replace, Join, InStrRev, StrReverse, Filter.
' Регулярные выражения не используются - разбор посимвольный.
'==============================================================================
Option Explicit

'--- Параметры ----------------------------------------------------------------
Private Const BA_VERSION      As String = "1.0.0"
Private Const BA_PREFIX       As String = "АудитЛит"
Private Const BA_FONT         As String = "Times New Roman"
Private Const BA_FONTSIZE     As Single = 12
Private Const BA_BULK_DEFAULT As Long = 7
Private Const BA_MAXSOURCE    As Long = 2000
Private Const BA_MAXRANGE     As Long = 500
Private Const BA_MAXCONT      As Long = 2
Private Const BA_SNIPPET      As Long = 70
Private Const BA_MAXDESC      As Long = 400

'--- Языки --------------------------------------------------------------------
Private Const BA_LANG_RU    As Long = 0
Private Const BA_LANG_EN    As Long = 1
Private Const BA_LANG_TJ    As Long = 2
Private Const BA_LANG_UNK   As Long = 3
Private Const BA_LANG_UNION As Long = 4     ' цель разрешения «любой список»
Private Const BA_LANG_MAX   As Long = 4

'--- Заголовки раздела литературы (сравнение по нормализованной строке) --------
Private Const BA_KEYS_RU As String = _
    "|список литературы|список литератури|список использованной литературы|" & _
    "|список использованных источников|список источников|литература|" & _
    "|использованная литература|использованные источники|источники|" & _
    "|библиография|библиографический список|библиографический перечень|"
Private Const BA_KEYS_EN As String = _
    "|references|reference|reference list|references list|bibliography|" & _
    "|works cited|literature|literature cited|list of references|"
Private Const BA_KEYS_TJ As String = _
    "|адабиет|адабиёт|руйхати адабиет|руйхати адабиёт|фехристи адабиет|" & _
    "|фехристи адабиёт|сарчашмахо|"

'--- Абзацы документа ---------------------------------------------------------
Private mParaText()  As String
Private mParaStyle() As String
Private mParaList()  As String
Private mParaCount   As Long

'--- Секции документа ---------------------------------------------------------
' Многоязычная статья устроена как чередование блоков:
'   [рус. текст][Список литературы][англ. текст][References][тадж. текст][Адабиёт]
Private mSecKind() As Long          ' 0 = основной текст, 1 = список литературы
Private mSecFrom() As Long
Private mSecTo()   As Long
Private mSecLang() As Long
Private mSecCount  As Long

'--- Список литературы --------------------------------------------------------
Private mRefNum()  As Long
Private mRefDesc() As String
Private mRefPara() As Long
Private mRefLang() As Long
Private mRefCount  As Long
Private mRefExists(0 To BA_MAXSOURCE) As Boolean                  ' объединение всех списков
Private mRefExistsL(0 To BA_LANG_UNK, 0 To BA_MAXSOURCE) As Boolean
Private mListPresent(0 To BA_LANG_UNK) As Boolean
Private mListCount(0 To BA_LANG_UNK)   As Long
Private mListMax(0 To BA_LANG_UNK)     As Long
Private mListDead(0 To BA_LANG_UNK)    As Long
Private mListCnt   As Long              ' сколько языков имеют свой список
Private mRefDupe   As Long
Private mRefUnnum  As Long
Private mRefConsumed As Long

'--- Внутритекстовые ссылки ---------------------------------------------------
Private mCitRaw()     As String
Private mCitNums()    As String
Private mCitSize()    As Long
Private mCitPara()    As Long
Private mCitBulk()    As Boolean
Private mCitSnippet() As String
Private mCitRFrom()   As Long
Private mCitRTo()     As Long
Private mCitLang()    As Long           ' язык секции, в которой стоит ссылка
Private mCitTarget()  As Long           ' список, против которого она разрешается
Private mCitCount     As Long
Private mIgnored      As Long
Private mMalformed    As Long

'--- Сводные показатели -------------------------------------------------------
Private mCited(0 To BA_MAXSOURCE) As Boolean
Private mFreq(0 To BA_MAXSOURCE)  As Long
Private mCitedT(0 To BA_LANG_MAX, 0 To BA_MAXSOURCE) As Boolean  ' по цели разрешения
Private mLangWords(0 To BA_LANG_UNK) As Long
Private mLangCits(0 To BA_LANG_UNK)  As Long
Private mLangParas(0 To BA_LANG_UNK) As Long
Private mLangPhantom(0 To BA_LANG_UNK) As Long
Private mWordCount   As Long
Private mBodyParas   As Long
Private mTailParas   As Long
Private mDetectMethod As String
Private mBulkLimit   As Long
'--- Библиометрический профиль -------------------------------------------------
Private mBibTotal   As Long
Private mBibDated   As Long
Private mBibYears() As Long
Private mBibDoi     As Long
Private mBibEn      As Long
Private mBibRu      As Long
Private mBibTj      As Long
Private mBibEnDoi   As Long
Private mBibScopus  As Long
Private mBibWos     As Long
Private mBibOldest  As Long
Private mBibNewest  As Long
Private mBibMedian  As Long
Private mBibRecent5 As Long
Private mBibRecent10 As Long
Private mBucketLabel() As String
Private mBucketFrom()  As Long
Private mBucketTo()    As Long
Private mBucketCount() As Long
Private mBucketN    As Long

Private mCrossIssues() As String
Private mCrossCount  As Long

'--- Рабочий буфер разбора скобки ---------------------------------------------
Private mScratch()   As Long
Private mScratchN    As Long


'==============================================================================
' 1. ТОЧКА ВХОДА И ИНТЕРФЕЙС
'==============================================================================

' Вызывается Word при загрузке шаблона из папки STARTUP.
Public Sub AutoExec()
    BuildToolbar
End Sub

' Панель инструментов. В Word 97-2003 это обычная плавающая панель,
' в Word 2007 и новее она появляется на вкладке ленты "Надстройки".
Private Sub BuildToolbar()
    Dim bar As Object
    Dim btn As Object

    On Error Resume Next
    Application.CommandBars("BiblioAudit").Delete
    On Error GoTo Fallback

    Set bar = Application.CommandBars.Add(Name:="BiblioAudit", _
                                          Position:=1, _
                                          Temporary:=True)

    Set btn = bar.Controls.Add(Type:=1, Temporary:=True)
    btn.Caption = "Аудит цитирования"
    btn.OnAction = "BiblioAuditRun"
    btn.Style = 2
    btn.TooltipText = "Сверить внутритекстовые ссылки со списком литературы"

    Set btn = bar.Controls.Add(Type:=1, Temporary:=True)
    btn.Caption = "О BiblioAudit"
    btn.OnAction = "BiblioAuditAbout"
    btn.Style = 2

    bar.Visible = True
    Exit Sub

Fallback:
    ' Панель недоступна - пользователь запустит макрос через Alt+F8.
End Sub

Public Sub BiblioAuditAbout()
    MsgBox "BiblioAudit " & BA_VERSION & vbCrLf & vbCrLf & _
           "Аудит цитирования по ГОСТ: мёртвые источники, фантомные ссылки," & vbCrLf & _
           "пакетные интервалы, плотность цитирования." & vbCrLf & vbCrLf & _
           "Запуск: панель ""BiblioAudit"" или Alt+F8 -> BiblioAuditRun.", _
           vbInformation, "BiblioAudit"
End Sub

'------------------------------------------------------------------------------
' Основная процедура.
'------------------------------------------------------------------------------
Public Sub BiblioAuditRun()
    Dim doc As Document
    Dim answer As String
    Dim savedPath As String

    On Error GoTo Failed

    If Application.Documents.Count = 0 Then
        MsgBox "Нет открытого документа.", vbExclamation, "BiblioAudit"
        Exit Sub
    End If

    Set doc = Application.ActiveDocument

    answer = InputBox("Порог пакетного цитирования" & vbCrLf & _
                      "(сколько источников в одной скобке считать избыточным):", _
                      "BiblioAudit " & BA_VERSION, CStr(BA_BULK_DEFAULT))
    If Len(answer) = 0 Then Exit Sub

    mBulkLimit = Val(answer)
    If mBulkLimit < 2 Then mBulkLimit = 2
    If mBulkLimit > 50 Then mBulkLimit = 50

    Application.ScreenUpdating = False
    Application.StatusBar = "BiblioAudit: чтение документа..."

    ReadParagraphs doc

    If mParaCount = 0 Then
        Application.ScreenUpdating = True
        Application.StatusBar = False
        MsgBox "Документ пуст.", vbExclamation, "BiblioAudit"
        Exit Sub
    End If

    Application.StatusBar = "BiblioAudit: разбор списка литературы..."
    AnalyseDocument

    Application.StatusBar = "BiblioAudit: формирование отчёта..."
    savedPath = BuildReportDocument(doc)

    Application.ScreenUpdating = True
    Application.StatusBar = False

    MsgBox "Аудит завершён." & vbCrLf & vbCrLf & _
           "Записей в списке: " & mRefCount & vbCrLf & _
           "Уникальных источников в тексте: " & CountCited & vbCrLf & _
           "Мёртвых источников: " & CountDead & vbCrLf & _
           "Фантомных ссылок: " & CountPhantom & vbCrLf & _
           "Пакетных интервалов: " & CountBulk & vbCrLf & vbCrLf & _
           "Отчёт сохранён:" & vbCrLf & savedPath, _
           vbInformation, "BiblioAudit"
    Exit Sub

Failed:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    MsgBox "Сбой выполнения." & vbCrLf & vbCrLf & _
           "Ошибка " & Err.Number & ": " & Err.Description, _
           vbCritical, "BiblioAudit"
End Sub


'------------------------------------------------------------------------------
' Диагностический вход без диалоговых окон: анализирует активный документ
' и возвращает показатели одной строкой. Используется автотестами сборки.
'------------------------------------------------------------------------------
Public Function BiblioAuditProbe(Optional ByVal bulkLimit As Long = 0) As String
    On Error GoTo Failed

    If Application.Documents.Count = 0 Then
        BiblioAuditProbe = "ERR|нет документа"
        Exit Function
    End If

    If bulkLimit < 2 Then bulkLimit = BA_BULK_DEFAULT
    mBulkLimit = bulkLimit

    ReadParagraphs Application.ActiveDocument
    If mParaCount = 0 Then
        BiblioAuditProbe = "ERR|документ пуст"
        Exit Function
    End If

    AnalyseDocument

    ' Строка собирается пошагово: у VBA предел в 24 продолжения строки на оператор.
    Dim r As String
    r = "OK"
    r = r & "|refs=" & mRefCount
    r = r & "|cited=" & CountCited
    r = r & "|resolved=" & CountResolved
    r = r & "|occ=" & mCitCount
    r = r & "|dead=" & CountDead
    r = r & "|phantom=" & CountPhantom
    r = r & "|bulk=" & CountBulk
    r = r & "|words=" & mWordCount
    r = r & "|tail=" & mTailParas
    r = r & "|ignored=" & mIgnored
    r = r & "|malformed=" & mMalformed
    r = r & "|score=" & IntegrityScore
    r = r & "|lists=" & mListCnt
    r = r & "|sections=" & mSecCount
    r = r & "|cross=" & mCrossCount
    r = r & "|ru=" & LangDigest(BA_LANG_RU)
    r = r & "|en=" & LangDigest(BA_LANG_EN)
    r = r & "|tj=" & LangDigest(BA_LANG_TJ)
    r = r & "|dated=" & mBibDated
    r = r & "|oldest=" & mBibOldest
    r = r & "|newest=" & mBibNewest
    r = r & "|median=" & mBibMedian
    r = r & "|recent5=" & mBibRecent5
    r = r & "|recent10=" & mBibRecent10
    r = r & "|doi=" & mBibDoi
    r = r & "|enref=" & mBibEn
    r = r & "|endoi=" & mBibEnDoi
    r = r & "|ruref=" & mBibRu
    r = r & "|scopus=" & mBibScopus
    r = r & "|wos=" & mBibWos
    r = r & "|buckets=" & BucketDigest
    r = r & "|method=" & mDetectMethod
    r = r & "|numbers=" & CompressCited
    BiblioAuditProbe = r
    Exit Function

Failed:
    BiblioAuditProbe = "ERR|" & Err.Number & " " & Err.Description
End Function

' Корзины по годам одной строкой: метка:количество через точку с запятой.
Private Function BucketDigest() As String
    Dim i As Long, out As String

    For i = 1 To mBucketN
        out = out & mBucketLabel(i) & ":" & mBucketCount(i) & ";"
    Next i
    BucketDigest = out
End Function

' Компактная сводка по одному языку: слов/ссылок/записей/мёртвых/фантомов.
Private Function LangDigest(ByVal idx As Long) As String
    LangDigest = mLangWords(idx) & ":" & mLangCits(idx) & ":" & _
                 mListCount(idx) & ":" & mListDead(idx) & ":" & mLangPhantom(idx)
End Function


'==============================================================================
' 2. СТРОКОВЫЕ ПОМОЩНИКИ (без Split / Replace / Join)
'==============================================================================

Private Function IsDigitChar(ByVal ch As String) As Boolean
    Dim c As Long
    If Len(ch) = 0 Then Exit Function
    c = AscW(ch)
    IsDigitChar = (c >= 48 And c <= 57)
End Function

' Схлопывает любые пробельные символы Word в одиночный пробел и обрезает края.
Private Function NormalizeSpaces(ByVal s As String) As String
    Dim i As Long, c As Long, ch As String
    Dim out As String, gap As Boolean

    gap = True
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        c = AscW(ch)
        If c = 32 Or c = 9 Or c = 10 Or c = 11 Or c = 13 Or c = 160 Or c = 7 Then
            If Not gap Then
                out = out & " "
                gap = True
            End If
        Else
            out = out & ch
            gap = False
        End If
    Next i

    If Len(out) > 0 Then
        If Right$(out, 1) = " " Then out = Left$(out, Len(out) - 1)
    End If
    NormalizeSpaces = out
End Function

' Приводит все типографские тире к обычному дефису.
Private Function NormalizeDashes(ByVal s As String) As String
    Dim i As Long, c As Long, ch As String, out As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        c = AscW(ch)
        If (c >= 8208 And c <= 8213) Or c = 8722 Or c = 8211 Or c = 8212 Then
            out = out & "-"
        Else
            out = out & ch
        End If
    Next i
    NormalizeDashes = out
End Function

' Нижний регистр + свёртка ё->е и таджикских букв к русской основе,
' чтобы список ключевых слов оставался в пределах кодовой страницы 1251.
Private Function FoldKey(ByVal s As String) As String
    Dim i As Long, c As Long, ch As String, out As String

    s = LCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        c = AscW(ch)
        Select Case c
            ' Таджикские буквы записаны кодами: сам файл хранится в CP1251,
            ' где этих символов нет.
            Case 1105:       out = out & "е"   ' U+0451 русское Е с диерезисом
            Case 1170, 1171: out = out & "г"   ' U+0492/0493 Г с чертой
            Case 1178, 1179: out = out & "к"   ' U+049A/049B К с нижним хвостом
            Case 1202, 1203: out = out & "х"   ' U+04B2/04B3 Х с нижним хвостом
            Case 1206, 1207: out = out & "ч"   ' U+04B6/04B7 Ч с нижним хвостом
            Case 1250, 1251: out = out & "и"   ' U+04E2/04E3 И с макроном
            Case 1262, 1263: out = out & "у"   ' U+04EE/04EF У с макроном
            Case Else:       out = out & ch
        End Select
    Next i
    FoldKey = out
End Function

' Буква таджикской кириллицы, отсутствующая в русском алфавите.
Private Function IsTajikCode(ByVal c As Long) As Boolean
    Select Case c
        Case 1170, 1171, 1178, 1179, 1202, 1203, _
             1206, 1207, 1250, 1251, 1262, 1263
            IsTajikCode = True
    End Select
End Function

' Подсчёт букв по алфавитам.
Private Sub CountScripts(ByVal s As String, ByRef latin As Long, _
                         ByRef cyr As Long, ByRef taj As Long)
    Dim i As Long, c As Long

    latin = 0: cyr = 0: taj = 0
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If (c >= 65 And c <= 90) Or (c >= 97 And c <= 122) Then
            latin = latin + 1
        ElseIf c >= 1024 And c <= 1279 Then
            cyr = cyr + 1
            If IsTajikCode(c) Then taj = taj + 1
        End If
    Next i
End Sub

' Язык связного фрагмента: BA_LANG_RU / EN / TJ / UNK.
' Таджикский отделяется от русского по доле специфических букв: в связном
' таджикском тексте их 3-8 %, в русском может встретиться одна в фамилии.
Private Function DetectLanguage(ByVal s As String) As Long
    Dim latin As Long, cyr As Long, taj As Long

    CountScripts s, latin, cyr, taj

    If latin + cyr < 12 Then
        DetectLanguage = BA_LANG_UNK
    ElseIf cyr > latin Then
        If taj >= 3 And (taj / cyr) >= 0.012 Then
            DetectLanguage = BA_LANG_TJ
        Else
            DetectLanguage = BA_LANG_RU
        End If
    Else
        DetectLanguage = BA_LANG_EN
    End If
End Function

' Язык короткой строки (заголовка): порог по доле здесь не работает,
' в заголовке «Руйхати адабиёт» специфическая буква всего одна.
Private Function DetectLanguageShort(ByVal s As String) As Long
    Dim latin As Long, cyr As Long, taj As Long

    CountScripts s, latin, cyr, taj

    If latin + cyr = 0 Then
        DetectLanguageShort = BA_LANG_UNK
    ElseIf taj >= 1 Then
        DetectLanguageShort = BA_LANG_TJ
    ElseIf cyr > latin Then
        DetectLanguageShort = BA_LANG_RU
    Else
        DetectLanguageShort = BA_LANG_EN
    End If
End Function

Private Function LangName(ByVal idx As Long) As String
    Select Case idx
        Case BA_LANG_RU: LangName = "русский"
        Case BA_LANG_EN: LangName = "английский"
        Case BA_LANG_TJ: LangName = "таджикский"
        Case Else:       LangName = "не определён"
    End Select
End Function

' Убирает завершающие символы из набера stripChars.
Private Function StripTrailing(ByVal s As String, ByVal stripChars As String) As String
    Do While Len(s) > 0
        If InStr(1, stripChars, Right$(s, 1)) > 0 Then
            s = Left$(s, Len(s) - 1)
        Else
            Exit Do
        End If
    Loop
    StripTrailing = s
End Function

' Снимает ведущую нумерацию заголовка: "3.", "3.1)", "IV." и т.п.
Private Function StripLeadingNumbering(ByVal s As String) As String
    Dim i As Long, ch As String, seen As Boolean

    i = 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If IsDigitChar(ch) Or ch = "." Then
            seen = True
            i = i + 1
        ElseIf ch = ")" And seen Then
            i = i + 1
        Else
            Exit Do
        End If
    Loop

    If Not seen Then
        StripLeadingNumbering = s
        Exit Function
    End If

    Do While i <= Len(s)
        If Mid$(s, i, 1) = " " Then i = i + 1 Else Exit Do
    Loop

    If i > Len(s) Then
        StripLeadingNumbering = s
    Else
        StripLeadingNumbering = Mid$(s, i)
    End If
End Function

' Число слов в строке.
Private Function CountWords(ByVal s As String) As Long
    Dim i As Long, n As Long, inWord As Boolean

    For i = 1 To Len(s)
        If Mid$(s, i, 1) = " " Then
            inWord = False
        Else
            If Not inWord Then n = n + 1
            inWord = True
        End If
    Next i
    CountWords = n
End Function

' Русские окончания числительных.
Private Function Plural(ByVal n As Long, ByVal one As String, _
                        ByVal few As String, ByVal many As String) As String
    Dim r As Long, r1 As Long

    r = Abs(n) Mod 100
    r1 = r Mod 10
    If r > 10 And r < 20 Then
        Plural = many
    ElseIf r1 > 1 And r1 < 5 Then
        Plural = few
    ElseIf r1 = 1 Then
        Plural = one
    Else
        Plural = many
    End If
End Function

' Сжимает 1,2,3,7,9,10 в "1-3, 7, 9-10".
Private Function CompressCited() As String
    Dim n As Long, startN As Long, prevN As Long
    Dim out As String, opened As Boolean

    For n = 1 To BA_MAXSOURCE
        If mCited(n) Then
            If Not opened Then
                startN = n
                prevN = n
                opened = True
            ElseIf n = prevN + 1 Then
                prevN = n
            Else
                out = out & FlushRange(startN, prevN)
                startN = n
                prevN = n
            End If
        End If
    Next n

    If opened Then out = out & FlushRange(startN, prevN)
    If Len(out) = 0 Then
        CompressCited = "-"
    Else
        CompressCited = Mid$(out, 3)     ' снять ведущее ", "
    End If
End Function

Private Function FlushRange(ByVal a As Long, ByVal b As Long) As String
    If a = b Then
        FlushRange = ", " & a
    ElseIf b = a + 1 Then
        FlushRange = ", " & a & ", " & b
    Else
        FlushRange = ", " & a & "-" & b
    End If
End Function


'==============================================================================
' 3. ЧТЕНИЕ ДОКУМЕНТА
'==============================================================================

Private Sub ReadParagraphs(doc As Document)
    Dim p As Paragraph
    Dim i As Long

    mParaCount = doc.Paragraphs.Count
    If mParaCount = 0 Then Exit Sub

    ReDim mParaText(1 To mParaCount)
    ReDim mParaStyle(1 To mParaCount)
    ReDim mParaList(1 To mParaCount)

    i = 0
    For Each p In doc.Paragraphs
        i = i + 1
        If i > mParaCount Then Exit For

        mParaText(i) = NormalizeSpaces(p.Range.Text)

        mParaStyle(i) = ""
        On Error Resume Next
        mParaStyle(i) = CStr(p.Style)
        On Error GoTo 0

        ' Автонумерация: Word не включает "1." в текст абзаца.
        mParaList(i) = ""
        On Error Resume Next
        If p.Range.ListFormat.ListType <> 0 Then
            mParaList(i) = NormalizeSpaces(p.Range.ListFormat.ListString)
        End If
        On Error GoTo 0
    Next p
End Sub

' Текст абзаца с подставленным номером автосписка.
Private Function EffectiveText(ByVal i As Long) As String
    If Len(mParaList(i)) > 0 Then
        EffectiveText = mParaList(i) & " " & mParaText(i)
    Else
        EffectiveText = mParaText(i)
    End If
End Function


'==============================================================================
' 4. РАЗБОР СТРУКТУРЫ
'==============================================================================

Private Function IsReferenceHeading(ByVal i As Long) As Boolean
    Dim t As String

    t = mParaText(i)
    If Len(t) = 0 Or Len(t) > 80 Then Exit Function

    t = FoldKey(StripLeadingNumbering(t))
    t = StripTrailing(t, ":. ")
    If Len(t) = 0 Then Exit Function

    t = "|" & t & "|"
    IsReferenceHeading = (InStr(1, BA_KEYS_RU, t) > 0) Or _
                         (InStr(1, BA_KEYS_EN, t) > 0) Or _
                         (InStr(1, BA_KEYS_TJ, t) > 0)
End Function

' Новый структурный блок: стиль заголовка либо короткая строка капсом.
Private Function IsHeadingLike(ByVal i As Long) As Boolean
    Dim st As String, t As String, letters As String
    Dim j As Long, ch As String, c As Long

    st = FoldKey(mParaStyle(i))
    If InStr(1, st, "заголовок") > 0 Or InStr(1, st, "heading") > 0 Then
        IsHeadingLike = True
        Exit Function
    End If

    If IsReferenceHeading(i) Then
        IsHeadingLike = True
        Exit Function
    End If

    t = mParaText(i)
    If Len(t) = 0 Or Len(t) > 120 Then Exit Function

    For j = 1 To Len(t)
        ch = Mid$(t, j, 1)
        c = AscW(ch)
        If (c >= 65 And c <= 90) Or (c >= 97 And c <= 122) Or _
           (c >= 1040 And c <= 1103) Or c = 1025 Or c = 1105 Or _
           (c >= 1168 And c <= 1279) Then
            letters = letters & ch
        End If
    Next j

    If Len(letters) < 8 Then Exit Function
    IsHeadingLike = (letters = UCase$(letters))
End Function

' Библиографическая запись: "1. Автор", "1) Автор", "[1] Автор".
Private Function MatchRefEntry(ByVal src As String, ByRef num As Long, _
                               ByRef desc As String) As Boolean
    Dim t As String, i As Long, ch As String, digits As String

    t = NormalizeSpaces(src)
    If Len(t) = 0 Then Exit Function

    i = 1
    If Mid$(t, i, 1) = "[" Then i = i + 1

    Do While i <= Len(t)
        ch = Mid$(t, i, 1)
        If IsDigitChar(ch) Then
            digits = digits & ch
            If Len(digits) > 4 Then Exit Function
            i = i + 1
        Else
            Exit Do
        End If
    Loop
    If Len(digits) = 0 Then Exit Function

    Do While i <= Len(t)
        ch = Mid$(t, i, 1)
        If ch = "]" Or ch = "." Or ch = ")" Then i = i + 1 Else Exit Do
    Loop

    If i > Len(t) Then Exit Function
    If Mid$(t, i, 1) <> " " Then Exit Function

    Do While i <= Len(t)
        If Mid$(t, i, 1) = " " Then i = i + 1 Else Exit Do
    Loop
    If i > Len(t) Then Exit Function

    num = Val(digits)
    If num < 1 Or num > BA_MAXSOURCE Then Exit Function

    desc = Mid$(t, i)
    MatchRefEntry = True
End Function

' Резервное определение: завершающий блок подряд идущих номеров, дошедший до 1.
Private Function FindTrailingBlock() As Long
    Dim i As Long, num As Long, desc As String
    Dim idx() As Long, val_() As Long, n As Long
    Dim runStart As Long, k As Long

    ReDim idx(1 To mParaCount)
    ReDim val_(1 To mParaCount)

    For i = 1 To mParaCount
        If MatchRefEntry(EffectiveText(i), num, desc) Then
            n = n + 1
            idx(n) = i
            val_(n) = num
        End If
    Next i

    FindTrailingBlock = 0
    If n < 3 Then Exit Function

    runStart = n
    For k = n - 1 To 1 Step -1
        If val_(k) = val_(runStart) - 1 Then
            runStart = k
        Else
            Exit For
        End If
    Next k

    If val_(runStart) <> 1 Then Exit Function
    If n - runStart + 1 < 3 Then Exit Function

    FindTrailingBlock = idx(runStart)
End Function


'==============================================================================
' 5. РАЗБОР СПИСКА ЛИТЕРАТУРЫ
'==============================================================================

' Разбирает один блок списка литературы, начиная с абзаца firstIdx.
' Записи дописываются в общие массивы с пометкой языка langIdx.
' lastIdx возвращает индекс последнего абзаца, отнесённого к списку.
Private Sub ParseReferenceBlock(ByVal firstIdx As Long, ByVal langIdx As Long, _
                                ByRef lastIdx As Long)
    Dim i As Long, num As Long, desc As String
    Dim curr As Long, contRun As Long
    Dim line_ As String

    lastIdx = firstIdx - 1
    curr = 0
    contRun = 0
    If firstIdx < 1 Or firstIdx > mParaCount Then Exit Sub

    For i = firstIdx To mParaCount
        line_ = EffectiveText(i)
        If Len(line_) = 0 Then GoTo NextPara

        If MatchRefEntry(line_, num, desc) Then
            mRefCount = mRefCount + 1
            mRefNum(mRefCount) = num
            mRefDesc(mRefCount) = desc
            mRefPara(mRefCount) = i
            mRefLang(mRefCount) = langIdx
            curr = mRefCount
            contRun = 0
            lastIdx = i

            If mRefExistsL(langIdx, num) Then
                mRefDupe = mRefDupe + 1
            Else
                mRefExistsL(langIdx, num) = True
                mListCount(langIdx) = mListCount(langIdx) + 1
                If num > mListMax(langIdx) Then mListMax(langIdx) = num
            End If
            mRefExists(num) = True
            GoTo NextPara
        End If

        If curr > 0 Then
            ' Список закончился - дальше снова обычный текст.
            If IsHeadingLike(i) Then Exit For

            contRun = contRun + 1
            If contRun > BA_MAXCONT Then Exit For

            mRefDesc(curr) = NormalizeSpaces(mRefDesc(curr) & " " & line_)
            If Len(mRefDesc(curr)) > BA_MAXDESC Then
                mRefDesc(curr) = Left$(mRefDesc(curr), BA_MAXDESC - 1) & ChrW(8230)
            End If
            lastIdx = i
        Else
            mRefUnnum = mRefUnnum + 1
            lastIdx = i
        End If

NextPara:
    Next i
End Sub

Private Sub AddSection(ByVal kind As Long, ByVal fromIdx As Long, _
                       ByVal toIdx As Long, ByVal langIdx As Long)
    Dim i As Long, buf As String

    If toIdx < fromIdx Then Exit Sub

    If langIdx < 0 Then
        ' Язык основного текста определяем по содержимому секции.
        For i = fromIdx To toIdx
            buf = buf & " " & mParaText(i)
            If Len(buf) > 4000 Then Exit For
        Next i
        langIdx = DetectLanguage(buf)
    End If

    mSecCount = mSecCount + 1
    mSecKind(mSecCount) = kind
    mSecFrom(mSecCount) = fromIdx
    mSecTo(mSecCount) = toIdx
    mSecLang(mSecCount) = langIdx
End Sub

' Язык последней добавленной текстовой секции - для списка без выразительного
' заголовка (например, найденного завершающим нумерованным блоком).
Private Function PrevBodyLang() As Long
    Dim i As Long

    For i = mSecCount To 1 Step -1
        If mSecKind(i) = 0 And mSecLang(i) <> BA_LANG_UNK Then
            PrevBodyLang = mSecLang(i)
            Exit Function
        End If
    Next i
    PrevBodyLang = BA_LANG_UNK
End Function

' Полная раскладка документа на секции.
Private Sub BuildLayout()
    Dim i As Long, cursor As Long, lastIdx As Long
    Dim saved As Long, langIdx As Long, fallback As Long

    ReDim mSecKind(1 To mParaCount + 2)
    ReDim mSecFrom(1 To mParaCount + 2)
    ReDim mSecTo(1 To mParaCount + 2)
    ReDim mSecLang(1 To mParaCount + 2)
    ReDim mRefNum(1 To mParaCount + 1)
    ReDim mRefDesc(1 To mParaCount + 1)
    ReDim mRefPara(1 To mParaCount + 1)
    ReDim mRefLang(1 To mParaCount + 1)

    mSecCount = 0
    mRefCount = 0
    mRefDupe = 0
    mRefUnnum = 0
    mRefConsumed = 0
    mDetectMethod = "раздел не обнаружен"

    cursor = 1
    i = 1

    Do While i <= mParaCount
        If IsReferenceHeading(i) Then
            saved = mRefCount
            langIdx = DetectLanguageShort(mParaText(i))
            If langIdx = BA_LANG_UNK Then langIdx = PrevBodyLang()

            ParseReferenceBlock i + 1, langIdx, lastIdx

            If mRefCount > saved Then
                If i > cursor Then AddSection 0, cursor, i - 1, -1
                AddSection 1, i, lastIdx, langIdx
                mRefConsumed = lastIdx
                cursor = lastIdx + 1
                i = lastIdx + 1
                mDetectMethod = "по заголовку раздела"
            Else
                ' Ложное срабатывание - это обычный абзац.
                i = i + 1
            End If
        Else
            i = i + 1
        End If
    Loop

    If mRefCount = 0 Then
        ' Заголовков нет - пробуем завершающий нумерованный блок.
        fallback = FindTrailingBlock()
        If fallback > 0 Then
            If fallback > 1 Then AddSection 0, 1, fallback - 1, -1
            langIdx = PrevBodyLang()
            ParseReferenceBlock fallback, langIdx, lastIdx
            If mRefCount > 0 Then
                AddSection 1, fallback, lastIdx, langIdx
                mRefConsumed = lastIdx
                cursor = lastIdx + 1
                mDetectMethod = "по завершающему нумерованному блоку"
            End If
        End If
    End If

    If cursor <= mParaCount Then AddSection 0, cursor, mParaCount, -1

    ' Сколько языков имеют собственный список.
    mListCnt = 0
    For i = 0 To BA_LANG_UNK
        If mListCount(i) > 0 Then
            mListPresent(i) = True
            mListCnt = mListCnt + 1
        End If
    Next i
End Sub

' Против какого списка разрешается ссылка из секции языка langIdx.
Private Function ResolveTarget(ByVal langIdx As Long) As Long
    Dim i As Long

    If langIdx >= 0 And langIdx <= BA_LANG_UNK Then
        If mListPresent(langIdx) Then
            ResolveTarget = langIdx
            Exit Function
        End If
    End If

    ' Единственный список в документе обслуживает все языковые версии:
    ' русский перечень под английским переводом статьи - обычное дело.
    If mListCnt = 1 Then
        For i = 0 To BA_LANG_UNK
            If mListPresent(i) Then
                ResolveTarget = i
                Exit Function
            End If
        Next i
    End If

    ResolveTarget = BA_LANG_UNION
End Function


'==============================================================================
' 6. РАЗБОР ВНУТРИТЕКСТОВЫХ ССЫЛОК
'==============================================================================

' Токен вида "с. 25", "С.25-30", "p. 7", "pp. 7-9" - указание страниц, не номер.
Private Function IsPageLocator(ByVal token As String) As Boolean
    Dim t As String, i As Long, ch As String, head As String

    t = LCase$(NormalizeSpaces(token))
    If Len(t) = 0 Then Exit Function

    i = 1
    Do While i <= Len(t)
        ch = Mid$(t, i, 1)
        If IsDigitChar(ch) Or ch = "." Or ch = " " Or ch = "-" Then Exit Do
        head = head & ch
        i = i + 1
        If Len(head) > 5 Then Exit Function
    Loop

    If Len(head) = 0 Then Exit Function

    head = FoldKey(head)
    If InStr(1, "|с|c|ст|стр|p|pp|s|seite|саx|", "|" & head & "|") = 0 Then Exit Function

    ' Дальше должны идти только цифры, точки, дефисы и пробелы.
    Do While i <= Len(t)
        ch = Mid$(t, i, 1)
        If Not (IsDigitChar(ch) Or ch = "." Or ch = " " Or ch = "-") Then Exit Function
        i = i + 1
    Loop

    IsPageLocator = True
End Function

Private Sub ScratchReset()
    ReDim mScratch(1 To BA_MAXRANGE + 64)
    mScratchN = 0
End Sub

Private Sub ScratchAdd(ByVal n As Long)
    Dim k As Long

    For k = 1 To mScratchN
        If mScratch(k) = n Then Exit Sub
    Next k

    If mScratchN >= UBound(mScratch) Then Exit Sub
    mScratchN = mScratchN + 1
    mScratch(mScratchN) = n
End Sub

' Разбирает содержимое одной скобки. Возвращает True, если это цитата.
' Номера складываются в mScratch, максимальный диапазон - в rFrom/rTo.
Private Function ParseBracket(ByVal content As String, ByRef rFrom As Long, _
                              ByRef rTo As Long) As Boolean
    Dim s As String, i As Long, ch As String
    Dim token As String, numeric_ As Long
    Dim widest As Long

    ScratchReset
    rFrom = 0
    rTo = 0
    widest = 0

    s = NormalizeDashes(NormalizeSpaces(content))
    If Len(s) = 0 Then Exit Function

    token = ""
    For i = 1 To Len(s) + 1
        If i <= Len(s) Then ch = Mid$(s, i, 1) Else ch = ","

        If ch = "," Or ch = ";" Then
            If Len(NormalizeSpaces(token)) > 0 Then
                If HandleToken(NormalizeSpaces(token), rFrom, rTo, widest) Then
                    numeric_ = numeric_ + 1
                End If
            End If
            token = ""
        Else
            token = token & ch
        End If
    Next i

    ParseBracket = (numeric_ > 0)
End Function

' Обрабатывает один токен внутри скобки. True, если это номер или диапазон.
Private Function HandleToken(ByVal token As String, ByRef rFrom As Long, _
                             ByRef rTo As Long, ByRef widest As Long) As Boolean
    Dim dash As Long, i As Long, ch As String
    Dim leftPart As String, rightPart As String
    Dim a As Long, b As Long, n As Long

    ' Чистое число?
    Dim allDigits As Boolean
    allDigits = True
    For i = 1 To Len(token)
        If Not IsDigitChar(Mid$(token, i, 1)) Then
            allDigits = False
            Exit For
        End If
    Next i

    If allDigits And Len(token) > 0 And Len(token) <= 4 Then
        n = Val(token)
        If n >= 1 And n <= BA_MAXSOURCE Then
            ScratchAdd n
            HandleToken = True
        Else
            mMalformed = mMalformed + 1
        End If
        Exit Function
    End If

    ' Диапазон "a-b"?
    dash = InStr(1, token, "-")
    If dash > 1 And dash < Len(token) Then
        leftPart = NormalizeSpaces(Left$(token, dash - 1))
        rightPart = NormalizeSpaces(Mid$(token, dash + 1))

        If IsAllDigits(leftPart) And IsAllDigits(rightPart) Then
            a = Val(leftPart)
            b = Val(rightPart)

            If b < a Then
                mMalformed = mMalformed + 1
            ElseIf b - a + 1 > BA_MAXRANGE Then
                mMalformed = mMalformed + 1
            ElseIf b > BA_MAXSOURCE Or a < 1 Then
                mMalformed = mMalformed + 1
            Else
                For n = a To b
                    ScratchAdd n
                Next n
                If (b - a + 1) > widest Then
                    widest = b - a + 1
                    rFrom = a
                    rTo = b
                End If
                HandleToken = True
            End If
            Exit Function
        End If
    End If

    ' Указание страниц - пропускаем молча.
    If IsPageLocator(token) Then Exit Function

    ' Прочее - скобка остаётся цитатой, если рядом были номера.
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    Dim i As Long

    If Len(s) = 0 Or Len(s) > 4 Then Exit Function
    For i = 1 To Len(s)
        If Not IsDigitChar(Mid$(s, i, 1)) Then Exit Function
    Next i
    IsAllDigits = True
End Function

' Контекст вокруг ссылки.
Private Function BuildSnippet(ByVal src As String, ByVal posOpen As Long, _
                              ByVal posClose As Long) As String
    Dim a As Long, b As Long, out As String

    a = posOpen - BA_SNIPPET
    If a < 1 Then a = 1
    b = posClose + BA_SNIPPET
    If b > Len(src) Then b = Len(src)

    out = NormalizeSpaces(Mid$(src, a, b - a + 1))
    If a > 1 Then out = ChrW(8230) & out
    If b < Len(src) Then out = out & ChrW(8230)
    BuildSnippet = out
End Function

' Сканирует диапазон абзацев на скобочные ссылки, помечая их языком секции.
Private Sub CollectCitations(ByVal fromIdx As Long, ByVal toIdx As Long, _
                             ByVal langIdx As Long)
    Dim i As Long, p As Long, q As Long
    Dim src As String, inner As String
    Dim rFrom As Long, rTo As Long
    Dim k As Long, nums As String
    Dim words As Long

    For i = fromIdx To toIdx
        If i < 1 Or i > mParaCount Then GoTo NextP

        src = mParaText(i)
        If Len(src) = 0 Then GoTo NextP

        words = CountWords(src)
        mWordCount = mWordCount + words
        mLangWords(langIdx) = mLangWords(langIdx) + words

        p = InStr(1, src, "[")
        Do While p > 0
            q = InStr(p + 1, src, "]")
            If q = 0 Then Exit Do

            inner = Mid$(src, p + 1, q - p - 1)

            If Len(inner) > 0 And Len(inner) <= 160 And InStr(1, inner, "[") = 0 Then
                If ParseBracket(inner, rFrom, rTo) Then
                    mCitCount = mCitCount + 1
                    ReDim Preserve mCitRaw(1 To mCitCount)
                    ReDim Preserve mCitNums(1 To mCitCount)
                    ReDim Preserve mCitSize(1 To mCitCount)
                    ReDim Preserve mCitPara(1 To mCitCount)
                    ReDim Preserve mCitBulk(1 To mCitCount)
                    ReDim Preserve mCitSnippet(1 To mCitCount)
                    ReDim Preserve mCitRFrom(1 To mCitCount)
                    ReDim Preserve mCitRTo(1 To mCitCount)
                    ReDim Preserve mCitLang(1 To mCitCount)
                    ReDim Preserve mCitTarget(1 To mCitCount)

                    nums = ","
                    For k = 1 To mScratchN
                        nums = nums & mScratch(k) & ","
                        mCited(mScratch(k)) = True
                        mFreq(mScratch(k)) = mFreq(mScratch(k)) + 1
                    Next k

                    mCitLang(mCitCount) = langIdx
                    mCitTarget(mCitCount) = BA_LANG_UNION   ' уточняется после раскладки
                    mLangCits(langIdx) = mLangCits(langIdx) + 1

                    mCitRaw(mCitCount) = "[" & NormalizeSpaces(inner) & "]"
                    mCitNums(mCitCount) = nums
                    mCitSize(mCitCount) = mScratchN
                    mCitPara(mCitCount) = i
                    mCitBulk(mCitCount) = (mScratchN > mBulkLimit)
                    mCitSnippet(mCitCount) = BuildSnippet(src, p, q)
                    mCitRFrom(mCitCount) = rFrom
                    mCitRTo(mCitCount) = rTo
                Else
                    mIgnored = mIgnored + 1
                End If
            End If

            p = InStr(q + 1, src, "[")
        Loop

NextP:
    Next i
End Sub


'==============================================================================
' 7. СВОДНЫЙ АНАЛИЗ
'==============================================================================

Private Sub AnalyseDocument()
    Dim i As Long, j As Long, n As Long, t As Long, L As Long
    Dim seenRefs As Boolean

    ' --- Сброс состояния --------------------------------------------------
    For i = 0 To BA_MAXSOURCE
        mCited(i) = False
        mFreq(i) = 0
        mRefExists(i) = False
        For j = 0 To BA_LANG_UNK
            mRefExistsL(j, i) = False
        Next j
        For j = 0 To BA_LANG_MAX
            mCitedT(j, i) = False
        Next j
    Next i

    For j = 0 To BA_LANG_UNK
        mListPresent(j) = False
        mListCount(j) = 0
        mListMax(j) = 0
        mListDead(j) = 0
        mLangWords(j) = 0
        mLangCits(j) = 0
        mLangParas(j) = 0
        mLangPhantom(j) = 0
    Next j

    mCitCount = 0
    mIgnored = 0
    mMalformed = 0
    mWordCount = 0
    mTailParas = 0
    mBodyParas = 0
    mCrossCount = 0
    ReDim mCrossIssues(1 To 32)

    ' --- Раскладка на секции ----------------------------------------------
    BuildLayout

    ' --- Сбор ссылок по текстовым секциям ---------------------------------
    seenRefs = False
    For i = 1 To mSecCount
        If mSecKind(i) = 1 Then
            seenRefs = True
        Else
            L = mSecLang(i)
            CollectCitations mSecFrom(i), mSecTo(i), L
            mLangParas(L) = mLangParas(L) + (mSecTo(i) - mSecFrom(i) + 1)
            mBodyParas = mBodyParas + (mSecTo(i) - mSecFrom(i) + 1)
            If seenRefs Then mTailParas = mTailParas + (mSecTo(i) - mSecFrom(i) + 1)
        End If
    Next i

    ' --- Разрешение ссылок против «своего» списка -------------------------
    For i = 1 To mCitCount
        t = ResolveTarget(mCitLang(i))
        mCitTarget(i) = t
        For n = 1 To BA_MAXSOURCE
            If mCited(n) Then
                If InStr(1, mCitNums(i), "," & n & ",") > 0 Then mCitedT(t, n) = True
            End If
        Next n
    Next i

    ' --- Мёртвые источники по языкам --------------------------------------
    For i = 1 To mRefCount
        L = mRefLang(i)
        n = mRefNum(i)
        If Not mCitedT(L, n) And Not mCitedT(BA_LANG_UNION, n) Then
            mListDead(L) = mListDead(L) + 1
        End If
    Next i

    ' --- Фантомные ссылки по языкам ---------------------------------------
    For i = 1 To mCitCount
        t = mCitTarget(i)
        For n = 1 To BA_MAXSOURCE
            If InStr(1, mCitNums(i), "," & n & ",") > 0 Then
                If Not RefExistsIn(t, n) Then
                    mLangPhantom(mCitLang(i)) = mLangPhantom(mCitLang(i)) + 1
                End If
            End If
        Next n
    Next i

    AnalyseBibliometrics
    BuildCrossLanguageIssues
End Sub

' Есть ли номер n в списке цели t (BA_LANG_UNION - в любом из списков).
Private Function RefExistsIn(ByVal t As Long, ByVal n As Long) As Boolean
    If t = BA_LANG_UNION Then
        RefExistsIn = mRefExists(n)
    Else
        RefExistsIn = mRefExistsL(t, n)
    End If
End Function

' Расхождения между языковыми версиями.
Private Sub BuildCrossLanguageIssues()
    Dim i As Long, baseL As Long, found As Boolean

    ' Сравнение объёма и нумерации списков.
    baseL = -1
    For i = 0 To BA_LANG_UNK
        If mListPresent(i) Then
            If baseL < 0 Then
                baseL = i
            Else
                If mListCount(i) <> mListCount(baseL) Then
                    AddCrossIssue "Списки различаются по объёму: " & LangName(baseL) & " - " & _
                        mListCount(baseL) & " " & _
                        Plural(mListCount(baseL), "запись", "записи", "записей") & ", " & _
                        LangName(i) & " - " & mListCount(i) & _
                        ". В многоязычной статье перечни источников должны совпадать."
                ElseIf mListMax(i) <> mListMax(baseL) Then
                    AddCrossIssue "Совпадает число записей, но расходится нумерация: " & _
                        LangName(baseL) & " доходит до " & mListMax(baseL) & ", " & _
                        LangName(i) & " - до " & mListMax(i) & "."
                End If
            End If
        End If
    Next i

    ' Языковые разделы без своего списка и без ссылок.
    For i = 0 To BA_LANG_UNK - 1
        If mLangParas(i) > 0 And mLangWords(i) >= 100 Then
            If Not mListPresent(i) And mListCnt > 1 Then
                AddCrossIssue "У раздела на " & LangName(i) & " языке (" & mLangWords(i) & " " & _
                    Plural(mLangWords(i), "слово", "слова", "слов") & _
                    ") нет собственного списка литературы."
            End If
            If mLangCits(i) = 0 Then
                AddCrossIssue "Раздел на " & LangName(i) & " языке (" & mLangWords(i) & " " & _
                    Plural(mLangWords(i), "слово", "слова", "слов") & _
                    ") не содержит ни одной внутритекстовой ссылки."
            End If
        End If
    Next i
End Sub

Private Sub AddCrossIssue(ByVal text_ As String)
    If mCrossCount >= UBound(mCrossIssues) Then Exit Sub
    mCrossCount = mCrossCount + 1
    mCrossIssues(mCrossCount) = text_
End Sub

Private Function CountCited() As Long
    Dim n As Long, c As Long

    For n = 1 To BA_MAXSOURCE
        If mCited(n) Then c = c + 1
    Next n
    CountCited = c
End Function

' Записи списков, реально отработанные в тексте.
Private Function CountResolved() As Long
    CountResolved = mRefCount - CountDead
End Function

Private Function CountDead() As Long
    Dim i As Long, c As Long

    For i = 0 To BA_LANG_UNK
        c = c + mListDead(i)
    Next i
    CountDead = c
End Function

' Различные пары «список-цель + номер», не находящие соответствия.
Private Function CountPhantom() As Long
    Dim t As Long, n As Long, c As Long

    For t = 0 To BA_LANG_MAX
        For n = 1 To BA_MAXSOURCE
            If mCitedT(t, n) Then
                If Not RefExistsIn(t, n) Then c = c + 1
            End If
        Next n
    Next t
    CountPhantom = c
End Function

Private Function CountBulk() As Long
    Dim i As Long, c As Long

    For i = 1 To mCitCount
        If mCitBulk(i) Then c = c + 1
    Next i
    CountBulk = c
End Function

Private Function Coverage() As Double
    If mRefCount = 0 Then Exit Function
    Coverage = CountResolved / mRefCount
End Function

Private Function Density() As Double
    If mWordCount = 0 Then Exit Function
    Density = (mCitCount / mWordCount) * 1000
End Function

Private Function AverageUses() As Double
    Dim n As Long, total As Long, res As Long

    res = CountResolved
    If res = 0 Then Exit Function

    For n = 1 To BA_MAXSOURCE
        If mCited(n) And mRefExists(n) Then total = total + mFreq(n)
    Next n
    AverageUses = total / res
End Function

' Интегральная оценка 0..100.
Private Function IntegrityScore() As Long
    Dim s As Double, deadRatio As Double

    s = 100
    If mRefCount > 0 Then deadRatio = CountDead / mRefCount

    s = s - Int(deadRatio * 50 + 0.5)

    If CountPhantom * 6 > 30 Then
        s = s - 30
    Else
        s = s - CountPhantom * 6
    End If

    If CountBulk * 4 > 20 Then
        s = s - 20
    Else
        s = s - CountBulk * 4
    End If

    If mWordCount >= 300 Then
        If Density < 2 Then
            s = s - 15
        ElseIf Density < 4 Then
            s = s - 8
        ElseIf Density < 6 Then
            s = s - 3
        End If
    End If

    If mRefDupe * 3 > 10 Then
        s = s - 10
    Else
        s = s - mRefDupe * 3
    End If

    If mCrossCount * 5 > 15 Then
        s = s - 15
    Else
        s = s - mCrossCount * 5
    End If

    If s < 0 Then s = 0
    If s > 100 Then s = 100
    IntegrityScore = CLng(Int(s))
End Function

Private Function VerdictLabel() As String
    Dim s As Long

    s = IntegrityScore
    If s >= 85 Then
        VerdictLabel = "Низкий риск. Аппарат цитирования согласован"
    ElseIf s >= 60 Then
        VerdictLabel = "Умеренный риск. Требуется точечная правка"
    Else
        VerdictLabel = "Высокий риск. Аппарат цитирования недостоверен"
    End If
End Function


'==============================================================================
' 7b. БИБЛИОМЕТРИЧЕСКИЙ ПРОФИЛЬ
'------------------------------------------------------------------------------
' Год издания, наличие DOI и язык записи берутся из самого описания.
' Индексация в Scopus и Web of Science по тексту НЕ определяется: это свойство
' внешних баз. Считается только явная пометка, проставленная автором.
'==============================================================================

' Наибольший правдоподобный год в описании записи.
Private Function ExtractYear(ByVal desc As String) As Long
    Dim i As Long, ch As String, run As String
    Dim y As Long, best As Long, limit As Long

    limit = Year(Now) + 1

    For i = 1 To Len(desc) + 1
        If i <= Len(desc) Then ch = Mid$(desc, i, 1) Else ch = " "

        If IsDigitChar(ch) Then
            run = run & ch
        Else
            If Len(run) = 4 Then
                y = Val(run)
                If y >= 1800 And y <= limit And y > best Then best = y
            End If
            run = ""
        End If
    Next i

    ExtractYear = best
End Function

' Описание без ссылок и идентификаторов - для определения языка записи.
Private Function StripIdentifiers(ByVal desc As String) As String
    Dim i As Long, ch As String, token As String, out As String
    Dim low As String

    For i = 1 To Len(desc) + 1
        If i <= Len(desc) Then ch = Mid$(desc, i, 1) Else ch = " "

        If ch = " " Then
            If Len(token) > 0 Then
                low = LCase$(token)
                If InStr(1, low, "://") = 0 _
                   And InStr(1, low, "www.") = 0 _
                   And InStr(1, low, "doi") = 0 _
                   And InStr(1, low, "10.") = 0 Then
                    out = out & token & " "
                End If
                token = ""
            End If
        Else
            token = token & ch
        End If
    Next i

    StripIdentifiers = out
End Function

' Язык библиографической записи: BA_LANG_RU / EN / TJ / UNK.
Private Function EntryLanguage(ByVal desc As String) As Long
    Dim latin As Long, cyr As Long, taj As Long

    CountScripts StripIdentifiers(desc), latin, cyr, taj

    If latin + cyr < 6 Then
        EntryLanguage = BA_LANG_UNK
    ElseIf cyr > latin Then
        If taj >= 2 And (taj / cyr) >= 0.012 Then
            EntryLanguage = BA_LANG_TJ
        Else
            EntryLanguage = BA_LANG_RU
        End If
    Else
        EntryLanguage = BA_LANG_EN
    End If
End Function

' Слово целиком: соседние символы не должны быть буквами или цифрами.
' Без этой проверки «wos» находится внутри фамилий вроде Woskowski.
Private Function ContainsWord(ByVal text As String, ByVal word As String) As Boolean
    Dim p As Long, before As Long, after As Long

    p = InStr(1, text, word)
    Do While p > 0
        before = 0
        after = 0
        If p > 1 Then before = AscW(Mid$(text, p - 1, 1))
        If p + Len(word) <= Len(text) Then after = AscW(Mid$(text, p + Len(word), 1))

        If Not IsWordCode(before) And Not IsWordCode(after) Then
            ContainsWord = True
            Exit Function
        End If
        p = InStr(p + 1, text, word)
    Loop
End Function

Private Function IsWordCode(ByVal c As Long) As Boolean
    IsWordCode = (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Or _
                 (c >= 97 And c <= 122) Or (c >= 1024 And c <= 1279)
End Function

' Есть ли в записи цифровой идентификатор DOI вида 10.xxxx/...
Private Function HasDoi(ByVal desc As String) As Boolean
    Dim i As Long, j As Long, digits As Long

    i = InStr(1, desc, "10.")
    Do While i > 0
        j = i + 3
        digits = 0
        Do While j <= Len(desc)
            If IsDigitChar(Mid$(desc, j, 1)) Then
                digits = digits + 1
                j = j + 1
            Else
                Exit Do
            End If
        Loop

        If digits >= 4 And j <= Len(desc) Then
            If Mid$(desc, j, 1) = "/" Then
                HasDoi = True
                Exit Function
            End If
        End If

        i = InStr(i + 1, desc, "10.")
    Loop
End Function

' Корзины: последние пять лет поштучно, дальше пятилетиями до самой ранней записи.
Private Sub BuildYearBuckets()
    Dim i As Long, k As Long, curY As Long
    Dim edge As Long, fromY As Long, guard As Long
    Dim placed As Boolean

    curY = Year(Now)
    ReDim mBucketLabel(1 To 20)
    ReDim mBucketFrom(1 To 20)
    ReDim mBucketTo(1 To 20)
    ReDim mBucketCount(1 To 20)
    mBucketN = 0

    For i = 0 To 4
        mBucketN = mBucketN + 1
        mBucketLabel(mBucketN) = CStr(curY - i)
        mBucketFrom(mBucketN) = curY - i
        mBucketTo(mBucketN) = curY - i
        mBucketCount(mBucketN) = 0
    Next i

    If mBibDated = 0 Then Exit Sub

    edge = curY - 5
    guard = 0
    Do While edge >= mBibOldest And guard < 10 And mBucketN < 19
        fromY = edge - 4
        mBucketN = mBucketN + 1
        mBucketLabel(mBucketN) = fromY & "-" & edge
        mBucketFrom(mBucketN) = fromY
        mBucketTo(mBucketN) = edge
        mBucketCount(mBucketN) = 0
        edge = fromY - 1
        guard = guard + 1
    Loop

    If mBibOldest <= edge Then
        mBucketN = mBucketN + 1
        mBucketLabel(mBucketN) = "до " & (edge + 1)
        mBucketFrom(mBucketN) = 0
        mBucketTo(mBucketN) = edge
        mBucketCount(mBucketN) = 0
    End If

    For i = 1 To mBibDated
        placed = False
        For k = 1 To mBucketN
            If Not placed Then
                If mBibYears(i) >= mBucketFrom(k) And mBibYears(i) <= mBucketTo(k) Then
                    mBucketCount(k) = mBucketCount(k) + 1
                    placed = True
                End If
            End If
        Next k
    Next i
End Sub

' Полный разбор всех записей всех списков.
Private Sub AnalyseBibliometrics()
    Dim i As Long, j As Long, y As Long, curY As Long
    Dim lang As Long, doiFlag As Boolean, low As String
    Dim tmp As Long

    curY = Year(Now)
    mBibTotal = mRefCount
    mBibDated = 0
    mBibDoi = 0
    mBibEn = 0
    mBibRu = 0
    mBibTj = 0
    mBibEnDoi = 0
    mBibScopus = 0
    mBibWos = 0
    mBibRecent5 = 0
    mBibRecent10 = 0
    mBibOldest = 0
    mBibNewest = 0
    mBibMedian = 0

    If mRefCount = 0 Then
        BuildYearBuckets
        Exit Sub
    End If

    ReDim mBibYears(1 To mRefCount)

    For i = 1 To mRefCount
        y = ExtractYear(mRefDesc(i))
        If y > 0 Then
            mBibDated = mBibDated + 1
            mBibYears(mBibDated) = y
            If mBibOldest = 0 Or y < mBibOldest Then mBibOldest = y
            If y > mBibNewest Then mBibNewest = y
            If y >= curY - 4 Then mBibRecent5 = mBibRecent5 + 1
            If y >= curY - 9 Then mBibRecent10 = mBibRecent10 + 1
        End If

        doiFlag = HasDoi(mRefDesc(i))
        If doiFlag Then mBibDoi = mBibDoi + 1

        lang = EntryLanguage(mRefDesc(i))
        Select Case lang
            Case BA_LANG_EN
                mBibEn = mBibEn + 1
                If doiFlag Then mBibEnDoi = mBibEnDoi + 1
            Case BA_LANG_RU: mBibRu = mBibRu + 1
            Case BA_LANG_TJ: mBibTj = mBibTj + 1
        End Select

        low = FoldKey(mRefDesc(i))
        If InStr(1, low, "scopus") > 0 Or InStr(1, low, "скопус") > 0 Then
            mBibScopus = mBibScopus + 1
        End If
        If InStr(1, low, "web of science") > 0 Or ContainsWord(low, "wos") Then
            mBibWos = mBibWos + 1
        End If
    Next i

    ' Медиана: сортировка вставками, записей немного.
    For i = 2 To mBibDated
        tmp = mBibYears(i)
        j = i - 1
        Do While j >= 1
            If mBibYears(j) > tmp Then
                mBibYears(j + 1) = mBibYears(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        mBibYears(j + 1) = tmp
    Next i

    If mBibDated > 0 Then
        If mBibDated Mod 2 = 1 Then
            mBibMedian = mBibYears((mBibDated + 1) \ 2)
        Else
            ' Int(x + 0.5), а не CLng: CLng округляет к чётному (2022.5 -> 2022),
            ' а Math.round в JS-версии - вверх (2023). Реализации должны совпадать.
            mBibMedian = Int((mBibYears(mBibDated \ 2) + mBibYears(mBibDated \ 2 + 1)) / 2 + 0.5)
        End If
    End If

    BuildYearBuckets
End Sub

Private Function PctOf(ByVal part As Long, ByVal whole As Long) As String
    If whole = 0 Then
        PctOf = "0%"
    Else
        PctOf = CStr(CLng(part / whole * 100)) & "%"
    End If
End Function

'==============================================================================
' 8. ФОРМИРОВАНИЕ ОТЧЁТА
'==============================================================================

Private Function BuildReportDocument(srcDoc As Document) As String
    Dim rep As Document
    Dim baseName As String, targetPath As String

    Set rep = Application.Documents.Add

    baseName = BA_PREFIX & " " & SafeBaseName(srcDoc)

    WriteTitle rep, baseName
    WriteMeta rep
    WriteSection1 rep
    WriteSection2 rep
    WriteSection3 rep
    WriteSection4 rep
    WriteSection5 rep

    ApplyGlobalFormatting rep
    RemoveLeadingEmpty rep

    On Error Resume Next
    rep.BuiltInDocumentProperties("Title") = baseName
    On Error GoTo 0

    targetPath = SaveReport(rep, baseName, srcDoc)
    BuildReportDocument = targetPath
End Function

' Имя исходного файла без расширения и без запрещённых символов.
Private Function SafeBaseName(srcDoc As Document) As String
    Dim nm As String, i As Long, ch As String, out As String

    nm = srcDoc.Name
    i = InStr(1, nm, ".")
    Do While InStr(i + 1, nm, ".") > 0
        i = InStr(i + 1, nm, ".")
    Loop
    If i > 1 Then nm = Left$(nm, i - 1)

    For i = 1 To Len(nm)
        ch = Mid$(nm, i, 1)
        If InStr(1, "\/:*?""<>|", ch) > 0 Then
            out = out & " "
        Else
            out = out & ch
        End If
    Next i

    out = NormalizeSpaces(out)
    If Len(out) = 0 Then out = "Документ"
    SafeBaseName = out
End Function

Private Sub WriteTitle(rep As Document, ByVal titleText As String)
    Dim r As Range

    Set r = rep.Content
    r.Collapse 0                       ' wdCollapseEnd
    r.InsertAfter titleText & vbCr
    Set r = rep.Paragraphs(rep.Paragraphs.Count - 1).Range
    r.Font.Bold = True
    r.ParagraphFormat.Alignment = 1    ' wdAlignParagraphCenter
    r.ParagraphFormat.SpaceAfter = 6
End Sub

Private Sub WriteMeta(rep As Document)
    Dim s As String

    s = "Отчёт аудита цитирования. Сформировано: " & Format(Now, "dd.mm.yyyy hh:nn") & _
        ". Порог пакетного цитирования: более " & mBulkLimit & _
        " источников в одной скобке. Метод определения списка: " & mDetectMethod & "."

    AddParagraph rep, s, False, 0
    rep.Paragraphs(rep.Paragraphs.Count - 1).Range.Font.Italic = True
End Sub

Private Sub WriteSection1(rep As Document)
    Dim tbl As Table
    Dim rows_ As Long, r As Long
    Dim labels(1 To 12) As String
    Dim values(1 To 12) As String

    AddHeading rep, "1. Общее количество источников и уникальных упоминаний"

    labels(1) = "Записей в списке литературы":              values(1) = CStr(mRefCount)
    labels(2) = "Уникальных источников, упомянутых в тексте": values(2) = CStr(CountCited)
    labels(3) = "Из них разрешаются в списке":              values(3) = CStr(CountResolved)
    labels(4) = "Всего внутритекстовых ссылок (вхождений)": values(4) = CStr(mCitCount)
    labels(5) = "Охват списка":                             values(5) = CStr(CLng(Coverage * 100)) & "%"
    labels(6) = "Мёртвых источников":                       values(6) = CStr(CountDead)
    labels(7) = "Фантомных ссылок":                         values(7) = CStr(CountPhantom)
    labels(8) = "Пакетных интервалов (более " & mBulkLimit & ")": values(8) = CStr(CountBulk)
    labels(9) = "Слов в основном тексте":                   values(9) = CStr(mWordCount)
    labels(10) = "Плотность цитирования (на 1000 слов)":    values(10) = Format(Density, "0.0")
    labels(11) = "Среднее число обращений к источнику":     values(11) = Format(AverageUses, "0.00")
    labels(12) = "Цитируемые номера":                       values(12) = CompressCited

    rows_ = 13
    Set tbl = rep.Tables.Add(Range:=rep.Paragraphs(rep.Paragraphs.Count).Range, _
                             NumRows:=rows_, NumColumns:=2)

    tbl.Cell(1, 1).Range.Text = "Показатель"
    tbl.Cell(1, 2).Range.Text = "Значение"
    tbl.Rows(1).Range.Font.Bold = True

    For r = 1 To 12
        tbl.Cell(r + 1, 1).Range.Text = labels(r)
        tbl.Cell(r + 1, 2).Range.Text = values(r)
    Next r

    On Error Resume Next
    tbl.Borders(1).LineStyle = 1        ' wdBorderLeft
    tbl.Borders(2).LineStyle = 1        ' wdBorderRight
    tbl.Borders(3).LineStyle = 1        ' wdBorderTop
    tbl.Borders(4).LineStyle = 1        ' wdBorderBottom
    tbl.Borders(5).LineStyle = 1        ' wdBorderHorizontal
    tbl.Borders(6).LineStyle = 1        ' wdBorderVertical
    tbl.Rows(1).HeadingFormat = True
    tbl.PreferredWidthType = 2          ' wdPreferredWidthPercent
    tbl.PreferredWidth = 100
    On Error GoTo 0

    AddParagraph rep, "", False, 0
    WriteLanguageTable rep
    WriteYearTable rep
    WriteBibliometricTable rep
End Sub

' Разрез по языковым версиям - вторая таблица раздела 1.
Private Sub WriteLanguageTable(rep As Document)
    Dim tbl As Table
    Dim langs(0 To BA_LANG_UNK) As Boolean
    Dim i As Long, rows_ As Long, r As Long

    rows_ = 0
    For i = 0 To BA_LANG_UNK
        If mLangWords(i) > 0 Or mListCount(i) > 0 Then
            langs(i) = True
            rows_ = rows_ + 1
        End If
    Next i

    If rows_ < 2 Then Exit Sub          ' одноязычный документ - таблица не нужна

    AddParagraph rep, "Разрез по языковым версиям (списков литературы в документе: " & _
        mListCnt & "):", False, 0

    Set tbl = rep.Tables.Add(Range:=rep.Paragraphs(rep.Paragraphs.Count).Range, _
                             NumRows:=rows_ + 1, NumColumns:=6)

    tbl.Cell(1, 1).Range.Text = "Язык"
    tbl.Cell(1, 2).Range.Text = "Слов"
    tbl.Cell(1, 3).Range.Text = "Ссылок"
    tbl.Cell(1, 4).Range.Text = "Записей"
    tbl.Cell(1, 5).Range.Text = "Мёртвых"
    tbl.Cell(1, 6).Range.Text = "Фантомов"
    tbl.Rows(1).Range.Font.Bold = True

    r = 1
    For i = 0 To BA_LANG_UNK
        If langs(i) Then
            r = r + 1
            tbl.Cell(r, 1).Range.Text = LangName(i)
            tbl.Cell(r, 2).Range.Text = CStr(mLangWords(i))
            tbl.Cell(r, 3).Range.Text = CStr(mLangCits(i))
            tbl.Cell(r, 4).Range.Text = CStr(mListCount(i))
            tbl.Cell(r, 5).Range.Text = CStr(mListDead(i))
            tbl.Cell(r, 6).Range.Text = CStr(mLangPhantom(i))
        End If
    Next i

    On Error Resume Next
    For i = 1 To 6
        tbl.Borders(i).LineStyle = 1
    Next i
    tbl.Rows(1).HeadingFormat = True
    tbl.PreferredWidthType = 2
    tbl.PreferredWidth = 100
    On Error GoTo 0

    AddParagraph rep, "", False, 0
End Sub

' Распределение источников по годам издания.
Private Sub WriteYearTable(rep As Document)
    Dim tbl As Table
    Dim i As Long, r As Long, rows_ As Long
    Dim show(1 To 21) As Boolean

    rows_ = 0
    For i = 1 To mBucketN
        ' Последние пять лет показываем всегда, пятилетия - только непустые.
        If i <= 5 Or mBucketCount(i) > 0 Then
            show(i) = True
            rows_ = rows_ + 1
        End If
    Next i
    If mBibTotal - mBibDated > 0 Then rows_ = rows_ + 1
    If rows_ = 0 Then Exit Sub

    AddParagraph rep, "Распределение источников по годам издания:", False, 0

    Set tbl = rep.Tables.Add(Range:=rep.Paragraphs(rep.Paragraphs.Count).Range, _
                             NumRows:=rows_ + 1, NumColumns:=3)

    tbl.Cell(1, 1).Range.Text = "Период"
    tbl.Cell(1, 2).Range.Text = "Источников"
    tbl.Cell(1, 3).Range.Text = "Доля"
    tbl.Rows(1).Range.Font.Bold = True

    r = 1
    For i = 1 To mBucketN
        If show(i) Then
            r = r + 1
            tbl.Cell(r, 1).Range.Text = mBucketLabel(i)
            tbl.Cell(r, 2).Range.Text = CStr(mBucketCount(i))
            tbl.Cell(r, 3).Range.Text = PctOf(mBucketCount(i), mBibTotal)
        End If
    Next i

    If mBibTotal - mBibDated > 0 Then
        r = r + 1
        tbl.Cell(r, 1).Range.Text = "год не определён"
        tbl.Cell(r, 2).Range.Text = CStr(mBibTotal - mBibDated)
        tbl.Cell(r, 3).Range.Text = PctOf(mBibTotal - mBibDated, mBibTotal)
    End If

    On Error Resume Next
    For i = 1 To 6
        tbl.Borders(i).LineStyle = 1
    Next i
    tbl.Rows(1).HeadingFormat = True
    tbl.PreferredWidthType = 2
    tbl.PreferredWidth = 100
    On Error GoTo 0

    AddParagraph rep, "", False, 0
End Sub

' Библиометрический профиль: глубина, DOI, языковой состав, пометки индексации.
Private Sub WriteBibliometricTable(rep As Document)
    Dim tbl As Table
    Dim labels(1 To 14) As String
    Dim values(1 To 14) As String
    Dim n As Long, i As Long, curY As Long

    If mBibTotal = 0 Then Exit Sub
    curY = Year(Now)

    n = n + 1: labels(n) = "Всего записей в списках":  values(n) = CStr(mBibTotal)
    n = n + 1: labels(n) = "Год издания определён":    values(n) = CStr(mBibDated)

    If mBibTotal - mBibDated > 0 Then
        n = n + 1: labels(n) = "Год издания не определён": values(n) = CStr(mBibTotal - mBibDated)
    End If

    If mBibDated > 0 Then
        n = n + 1: labels(n) = "Диапазон лет":   values(n) = mBibOldest & "-" & mBibNewest
        n = n + 1: labels(n) = "Медианный год":  values(n) = CStr(mBibMedian)
        n = n + 1: labels(n) = "За последние 5 лет (с " & (curY - 4) & ")"
                   values(n) = mBibRecent5 & " (" & PctOf(mBibRecent5, mBibTotal) & ")"
        n = n + 1: labels(n) = "За последние 10 лет (с " & (curY - 9) & ")"
                   values(n) = mBibRecent10 & " (" & PctOf(mBibRecent10, mBibTotal) & ")"
    End If

    n = n + 1: labels(n) = "Источников с DOI"
               values(n) = mBibDoi & " (" & PctOf(mBibDoi, mBibTotal) & ")"
    n = n + 1: labels(n) = "Англоязычных источников"
               values(n) = mBibEn & " (" & PctOf(mBibEn, mBibTotal) & ")"
    n = n + 1: labels(n) = "Из них с DOI":              values(n) = CStr(mBibEnDoi)
    n = n + 1: labels(n) = "Русскоязычных источников":  values(n) = CStr(mBibRu)

    If mBibTj > 0 Then
        n = n + 1: labels(n) = "Таджикоязычных источников": values(n) = CStr(mBibTj)
    End If

    n = n + 1: labels(n) = "Явная пометка Scopus в записи":          values(n) = CStr(mBibScopus)
    n = n + 1: labels(n) = "Явная пометка Web of Science в записи":  values(n) = CStr(mBibWos)

    AddParagraph rep, "Библиометрический профиль списка:", False, 0

    Set tbl = rep.Tables.Add(Range:=rep.Paragraphs(rep.Paragraphs.Count).Range, _
                             NumRows:=n + 1, NumColumns:=2)

    tbl.Cell(1, 1).Range.Text = "Показатель"
    tbl.Cell(1, 2).Range.Text = "Значение"
    tbl.Rows(1).Range.Font.Bold = True

    For i = 1 To n
        tbl.Cell(i + 1, 1).Range.Text = labels(i)
        tbl.Cell(i + 1, 2).Range.Text = values(i)
    Next i

    On Error Resume Next
    For i = 1 To 6
        tbl.Borders(i).LineStyle = 1
    Next i
    tbl.Rows(1).HeadingFormat = True
    tbl.PreferredWidthType = 2
    tbl.PreferredWidth = 100
    On Error GoTo 0

    AddParagraph rep, "", False, 0
    AddParagraph rep, IndexingCaveat, False, 0
End Sub

' Оговорка: индексацию по тексту записи установить нельзя.
Private Function IndexingCaveat() As String
    IndexingCaveat = "Принадлежность к Scopus и Web of Science по тексту записи не " & _
        "определяется: это свойство внешних баз, проверяемое только запросом к ним. " & _
        "Подсчитаны англоязычные источники, наличие DOI и явные пометки, " & _
        "проставленные автором."
End Function

Private Sub WriteSection2(rep As Document)
    Dim i As Long, dead As Long

    AddHeading rep, "2. Мёртвые источники (в списке есть, в тексте нет)"
    dead = CountDead

    If dead = 0 Then
        AddParagraph rep, "Не выявлено. Каждая позиция списка имеет минимум одно упоминание в тексте.", False, 0
        Exit Sub
    End If

    AddParagraph rep, "Всего: " & dead & " из " & mRefCount & " (" & _
        CStr(CLng(dead / mRefCount * 100)) & "% объёма списка).", False, 0

    Dim L As Long, tag As String
    For i = 1 To mRefCount
        L = mRefLang(i)
        If Not mCitedT(L, mRefNum(i)) And Not mCitedT(BA_LANG_UNION, mRefNum(i)) Then
            tag = ""
            If mListCnt > 1 Then tag = " (" & LangName(L) & " список)"
            AddParagraph rep, "[" & mRefNum(i) & "]" & tag & " " & mRefDesc(i), False, 18
        End If
    Next i
End Sub

Private Sub WriteSection3(rep As Document)
    Dim n As Long, i As Long, hits As Long
    Dim firstPara As Long, firstSnip As String, firstRaw As String

    AddHeading rep, "3. Фантомные ссылки (в тексте есть, в списке нет)"

    If CountPhantom = 0 Then
        AddParagraph rep, "Не выявлено. Все внутритекстовые номера разрешаются в списке литературы.", False, 0
        Exit Sub
    End If

    AddParagraph rep, "Всего: " & CountPhantom & ".", False, 0

    Dim t As Long, tag As String
    For t = 0 To BA_LANG_MAX
        For n = 1 To BA_MAXSOURCE
            If mCitedT(t, n) And Not RefExistsIn(t, n) Then
                hits = 0
                firstPara = 0
                firstSnip = ""
                firstRaw = ""

                For i = 1 To mCitCount
                    If mCitTarget(i) = t Then
                        If InStr(1, mCitNums(i), "," & n & ",") > 0 Then
                            hits = hits + 1
                            If firstPara = 0 Then
                                firstPara = mCitPara(i)
                                firstSnip = mCitSnippet(i)
                                firstRaw = mCitRaw(i)
                                tag = ""
                                If mListCnt > 1 Then
                                    tag = " (" & LangName(mCitLang(i)) & " раздел)"
                                End If
                            End If
                        End If
                    End If
                Next i

                AddParagraph rep, "[" & n & "]" & tag & " - " & hits & " " & _
                    Plural(hits, "вхождение", "вхождения", "вхождений") & _
                    "; первое: абзац " & firstPara & ", " & firstRaw & _
                    ". Контекст: " & firstSnip, False, 18
            End If
        Next n
    Next t
End Sub

Private Sub WriteSection4(rep As Document)
    Dim i As Long, extra As String

    AddHeading rep, "4. Подозрительные пакетные интервалы (более " & mBulkLimit & " источников)"

    If CountBulk = 0 Then
        AddParagraph rep, "Не выявлено. Ни одна скобка не превышает установленный порог.", False, 0
        Exit Sub
    End If

    AddParagraph rep, "Всего: " & CountBulk & ".", False, 0

    For i = 1 To mCitCount
        If mCitBulk(i) Then
            extra = ""
            If mCitRFrom(i) > 0 Then
                extra = "; максимальный диапазон " & mCitRFrom(i) & "-" & mCitRTo(i)
            End If

            AddParagraph rep, mCitRaw(i) & " - " & mCitSize(i) & " " & _
                Plural(mCitSize(i), "источник", "источника", "источников") & _
                " в одной скобке (абзац " & mCitPara(i) & ")" & extra & _
                ". Контекст: " & mCitSnippet(i), False, 18
        End If
    Next i
End Sub

Private Sub WriteSection5(rep As Document)
    Dim s As String, diag As String
    Dim i As Long

    AddHeading rep, "5. Экспертное заключение"

    AddParagraph rep, "Интегральная оценка: " & IntegrityScore & "/100. " & VerdictLabel & ".", False, 0

    s = "Список литературы содержит " & mRefCount & " " & _
        Plural(mRefCount, "запись", "записи", "записей") & _
        "; в тексте задействовано " & CountResolved & " (" & _
        CStr(CLng(Coverage * 100)) & "% охвата). Всего зафиксировано " & mCitCount & " " & _
        Plural(mCitCount, "внутритекстовая ссылка", "внутритекстовые ссылки", "внутритекстовых ссылок") & _
        " при объёме основного текста " & mWordCount & " " & _
        Plural(mWordCount, "слово", "слова", "слов") & " (" & Format(Density, "0.0") & " на 1000 слов)."
    AddParagraph rep, s, False, 0

    If CountDead = 0 And CountPhantom = 0 Then
        AddParagraph rep, "Двусторонняя сверка не выявила расхождений: каждая позиция списка " & _
            "отработана в тексте, каждая внутритекстовая ссылка разрешается в списке.", False, 0
    Else
        s = "Расхождения двусторонней сверки: "
        If CountDead > 0 Then
            s = s & CountDead & " " & Plural(CountDead, "позиция списка не цитируется", _
                "позиции списка не цитируются", "позиций списка не цитируются")
        End If
        If CountDead > 0 And CountPhantom > 0 Then s = s & "; "
        If CountPhantom > 0 Then
            s = s & CountPhantom & " " & Plural(CountPhantom, "ссылка не имеет", _
                "ссылки не имеют", "ссылок не имеют") & " соответствия в списке"
        End If
        AddParagraph rep, s & ".", False, 0
    End If

    If CountBulk > 0 Then
        AddParagraph rep, "Обнаружено " & CountBulk & " " & _
            Plural(CountBulk, "пакетный интервал", "пакетных интервала", "пакетных интервалов") & _
            ". Такие конструкции не позволяют соотнести конкретное утверждение с конкретным " & _
            "источником и функционально эквивалентны отсутствию ссылки.", False, 0
    End If

    If mBibTotal > 0 Then
        If mBibDated > 0 Then
            AddParagraph rep, "Хронологическая глубина: " & mBibOldest & "-" & mBibNewest & _
                ", медиана " & mBibMedian & "; за последние пять лет - " & mBibRecent5 & _
                " из " & mBibTotal & " (" & PctOf(mBibRecent5, mBibTotal) & "), за десять - " & _
                mBibRecent10 & " (" & PctOf(mBibRecent10, mBibTotal) & ").", False, 0
        Else
            AddParagraph rep, "Год издания не удалось определить ни у одной записи.", False, 0
        End If

        AddParagraph rep, "Состав: " & mBibEn & " " & _
            Plural(mBibEn, "англоязычный источник", "англоязычных источника", "англоязычных источников") & _
            " (" & PctOf(mBibEn, mBibTotal) & "), " & mBibDoi & " " & _
            Plural(mBibDoi, "запись", "записи", "записей") & " с DOI (" & _
            PctOf(mBibDoi, mBibTotal) & "), из них англоязычных с DOI - " & mBibEnDoi & ".", False, 0
    End If

    If mListCnt > 1 Then
        If mCrossCount > 0 Then
            AddParagraph rep, "Межъязыковая сверка - выявлены расхождения:", False, 0
            For i = 1 To mCrossCount
                AddParagraph rep, mCrossIssues(i), False, 18
            Next i
        Else
            AddParagraph rep, "Межъязыковая сверка: перечни источников во всех языковых " & _
                "версиях совпадают по объёму и нумерации.", False, 0
        End If
    End If

    diag = ""
    If mRefDupe > 0 Then diag = diag & "дублирующихся номеров в списке: " & mRefDupe & "; "
    If mMalformed > 0 Then diag = diag & "некорректных токенов в скобках: " & mMalformed & "; "
    If mIgnored > 0 Then diag = diag & "нечисловых скобок пропущено: " & mIgnored & "; "
    If mRefUnnum > 0 Then diag = diag & "ненумерованных строк в разделе литературы: " & mRefUnnum & "; "
    If mTailParas > 0 Then diag = diag & "абзацев после списка возвращено в анализ: " & mTailParas & "; "

    If Len(diag) > 0 Then
        AddParagraph rep, "Диагностика парсинга: " & Left$(diag, Len(diag) - 2) & ".", False, 0
    End If
End Sub


'==============================================================================
' 9. ФОРМАТИРОВАНИЕ И СОХРАНЕНИЕ
'==============================================================================

Private Sub AddParagraph(rep As Document, ByVal text_ As String, _
                         ByVal boldFlag As Boolean, ByVal indentPt As Single)
    Dim r As Range

    Set r = rep.Content
    r.Collapse 0                        ' wdCollapseEnd
    r.InsertAfter text_ & vbCr

    Set r = rep.Paragraphs(rep.Paragraphs.Count - 1).Range
    r.Font.Bold = boldFlag
    r.Font.Italic = False
    r.ParagraphFormat.LeftIndent = indentPt
    r.ParagraphFormat.FirstLineIndent = 0
    If indentPt > 0 Then
        r.ParagraphFormat.Alignment = 3 ' wdAlignParagraphJustify
    Else
        r.ParagraphFormat.Alignment = 3
    End If
End Sub

Private Sub AddHeading(rep As Document, ByVal text_ As String)
    Dim r As Range

    AddParagraph rep, text_, True, 0
    Set r = rep.Paragraphs(rep.Paragraphs.Count - 1).Range
    r.ParagraphFormat.Alignment = 0     ' wdAlignParagraphLeft
    r.ParagraphFormat.SpaceBefore = 6
End Sub

' Times New Roman 12, одинарный интервал, без отбивок между абзацами.
Private Sub ApplyGlobalFormatting(rep As Document)
    On Error Resume Next
    With rep.Content
        .Font.Name = BA_FONT
        .Font.Size = BA_FONTSIZE
        .ParagraphFormat.LineSpacingRule = 0    ' wdLineSpaceSingle
        .ParagraphFormat.SpaceAfter = 0
    End With
    On Error GoTo 0
End Sub

Private Sub RemoveLeadingEmpty(rep As Document)
    On Error Resume Next
    Do While rep.Paragraphs.Count > 1
        If Len(NormalizeSpaces(rep.Paragraphs(1).Range.Text)) = 0 Then
            rep.Paragraphs(1).Range.Delete
        Else
            Exit Do
        End If
    Loop
    On Error GoTo 0
End Sub

' Путь файловой системы (локальный диск или UNC), а не веб-адрес хранилища.
Private Function IsFileSystemPath(ByVal p As String) As Boolean
    If Len(p) < 2 Then Exit Function
    If InStr(1, p, "://") > 0 Then Exit Function          ' https://..., sharepoint
    If Left$(p, 2) = "\\" Then                            ' \\сервер\ресурс
        IsFileSystemPath = True
    ElseIf Mid$(p, 2, 1) = ":" Then                       ' C:\...
        IsFileSystemPath = True
    End If
End Function

' Сохраняет отчёт рядом с исходным документом. Возвращает полный путь.
Private Function SaveReport(rep As Document, ByVal baseName As String, _
                            srcDoc As Document) As String
    Dim folder_ As String, ext As String, fmt As Long
    Dim target As String, candidate As String, n As Long

    If Val(Application.Version) >= 12 Then
        fmt = 16                        ' wdFormatDocumentDefault (.docx)
        ext = ".docx"
    Else
        fmt = 0                         ' wdFormatDocument (.doc)
        ext = ".doc"
    End If

    ' Документ, открытый из OneDrive или SharePoint по ссылке, имеет в Path
    ' веб-адрес, а не путь файловой системы. Сохранить рядом такой отчёт нельзя:
    ' Dir и SaveAs дают ошибку 52 "Bad file name or number".
    folder_ = ""
    On Error Resume Next
    folder_ = srcDoc.Path
    On Error GoTo 0
    If Not IsFileSystemPath(folder_) Then folder_ = ""

    If Len(folder_) = 0 Then
        On Error Resume Next
        folder_ = Application.Options.DefaultFilePath(0)   ' wdDocumentsPath
        On Error GoTo 0
        If Not IsFileSystemPath(folder_) Then folder_ = ""
    End If

    If Len(folder_) = 0 Then folder_ = Environ$("USERPROFILE")
    If Not IsFileSystemPath(folder_) Then folder_ = "C:\"

    ' Уникализация имени. Dir может отказать на недоступном пути - тогда
    ' довольствуемся первым вариантом и полагаемся на обработчик SaveAs.
    candidate = folder_ & Application.PathSeparator & baseName & ext
    n = 1
    On Error GoTo NameChosen
    Do While Len(Dir(candidate)) > 0
        n = n + 1
        If n > 50 Then Exit Do
        candidate = folder_ & Application.PathSeparator & baseName & " (" & n & ")" & ext
    Loop
NameChosen:
    On Error GoTo 0
    target = candidate

    On Error GoTo SaveFailed
    rep.SaveAs FileName:=target, FileFormat:=fmt
    SaveReport = target
    Exit Function

SaveFailed:
    ' Папка недоступна на запись - оставляем документ открытым несохранённым.
    SaveReport = "не сохранён автоматически (сохраните вручную: " & baseName & ext & ")"
End Function
