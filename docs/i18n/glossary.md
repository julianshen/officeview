# Interface glossary

The words the viewer's interface uses in each language. They follow Microsoft Office, so a reader meets the same names
they know from Word, Excel and PowerPoint. Look here before translating a message, and add a term here before using a new
one. Claude has checked every translation against this list. No native speaker has reviewed it yet.

To check a translation, make the sheets with `bun scripts/i18n-review.ts <folder>`. There is one CSV file for each
language, with every message in English and in translation and the place where it is read. Excel and Numbers open them.
Send changes back by the message's key. The sheets are made from the source, so do not commit them.

`en-GB` differs from `en-US` in spelling only (colour, centre, cancelled). `zh-HK` uses the `zh-TW` word unless its own
column has one.

## Tone

| Language | Rule |
|---|---|
| `zh-CN`, `zh-TW`, `zh-HK` | Neutral and short. 请 / 請 before an instruction. Full-width punctuation. |
| `ja` | です・ます. Instructions end in してください. A space between Japanese and Latin words, as Office does. |
| `ko` | Statements in 합니다체. Instructions end in 하세요, as in Office. |
| `de` | Formal "Sie". |
| `es` | Neutral, for Spain and Latin America, with "usted". |

## Brackets and quotation marks

A value that Excel itself writes in brackets, such as (空白), and a code in brackets inside a name, such as 文本 (@), keep Excel's form.

| Language | Brackets | A name in quotation marks |
|---|---|---|
| `zh-CN` | Full width, no space: 图表（3） | “名称” |
| `zh-TW`, `zh-HK` | Full width, no space: 圖表（3） | 「名稱」 |
| `ja` | Half width, a space before and, inside a sentence, after: グラフ (3) | 「名前」 |
| `ko` | Half width, no space before: 차트(3). A space after a full sentence. | "이름" |
| `de` | Half width, a space before | „Name“ |
| `es` | Half width, a space before | “nombre” |

## General

| English | `zh-CN` | `zh-TW` | `zh-HK` | `ja` | `ko` | `de` | `es` |
|---|---|---|---|---|---|---|---|
| document | 文档 | 文件 | | ドキュメント | 문서 | Dokument | documento |
| page | 页面 | 頁面 | | ページ | 페이지 | Seite | página |
| file | 文件 | 檔案 | | ファイル | 파일 | Datei | archivo |
| thumbnail | 缩略图 | 縮圖 | | サムネイル | 축소판 그림 | Miniatur | miniatura |
| word (in a word count) | 字 | 字 | | 単語 | 단어 | Wort | palabra |
| option | 选项 | 選項 | | オプション | 옵션 | Option | opción |
| paragraph | 段落 | 段落 | | 段落 | 단락 | Absatz | párrafo |
| image | 图像 | 影像 | 圖像 | 画像 | 이미지 | Bild | imagen |
| viewer | 查看器 | 檢視器 | | ビューアー | 뷰어 | Ansicht | visor |
| toolbar | 工具栏 | 工具列 | | ツール バー | 도구 모음 | Symbolleiste | barra de herramientas |
| menu | 菜单 | 功能表 | | メニュー | 메뉴 | Menü | menú |
| dialog | 对话框 | 對話方塊 | | ダイアログ | 대화 상자 | Dialogfeld | cuadro de diálogo |
| find | 查找 | 尋找 | | 検索 | 찾기 | Suchen | buscar |
| match (a search result) | 匹配项 | 相符項目 | | 一致項目 | 일치 항목 | Treffer | coincidencia |
| match case | 区分大小写 | 大小寫須相符 | | 大文字と小文字を区別する | 대/소문자 구분 | Groß-/Kleinschreibung beachten | coincidir mayúsculas y minúsculas |
| copy | 复制 | 複製 | | コピー | 복사 | Kopieren | copiar |
| print | 打印 | 列印 | | 印刷 | 인쇄 | Drucken | imprimir |
| zoom | 缩放 | 縮放 | | ズーム | 확대/축소 | Zoom | zoom |
| fit width | 页宽 | 頁寬 | | ページ幅を基準 | 페이지 너비 | Seitenbreite | ancho de página |
| reset | 重置 | 重設 | | リセット | 다시 설정 | Zurücksetzen | restablecer |
| close | 关闭 | 關閉 | | 閉じる | 닫기 | Schließen | cerrar |
| cancel | 取消 | 取消 | | キャンセル | 취소 | Abbrechen | cancelar |
| apply | 应用 | 套用 | | 適用 | 적용 | Übernehmen | aplicar |
| appearance | 外观 | 外觀 | | 外観 | 모양 | Darstellung | apariencia |
| theme | 主题 | 佈景主題 | | テーマ | 테마 | Design | tema |
| accent color | 主题色 | 輔色 | | アクセント カラー | 강조 색 | Akzentfarbe | color de énfasis |
| light | 浅色 | 淺色 | | ライト | 밝게 | Hell | claro |
| dark | 深色 | 深色 | | ダーク | 어둡게 | Dunkel | oscuro |
| mode | 模式 | 模式 | | モード | 모드 | Modus | modo |
| custom | 自定义 | 自訂 | | カスタム | 사용자 지정 | Benutzerdefiniert | personalizado |
| view only | 仅供查看 | 僅供檢視 | | 表示専用 | 보기 전용 | Nur Ansicht | solo visualización |
| read-only | 只读 | 唯讀 | | 読み取り専用 | 읽기 전용 | schreibgeschützt | de solo lectura |
| index (for search) | 索引 | 索引 | | インデックス | 인덱싱 | indizieren | indexar |
| zoom in | 放大 | 放大 | | 拡大 | 확대 | Vergrößern | acercar |
| zoom out | 缩小 | 縮小 | | 縮小 | 축소 | Verkleinern | alejar |
| macro | 宏 | 巨集 | | マクロ | 매크로 | Makro | macro |
| module | 模块 | 模組 | | モジュール | 모듈 | Modul | módulo |
| procedure edits (cells a macro changed) | 过程所做的编辑 | 程序所做的編輯 | | プロシージャによる編集 | 프로시저가 편집한 내용 | Änderungen durch Prozeduren | cambios de los procedimientos |
| review (before agreeing to run) | 检查 | 檢查 | | 確認 | 검토 | prüfen | revisar |
| run (a macro) | 运行 | 執行 | | 実行 | 실행 | ausführen | ejecutar |
| signature | 签名 | 簽章 | | 署名 | 서명 | Signatur | firma |
| standard module | 标准模块 | 標準模組 | | 標準モジュール | 표준 모듈 | Standardmodul | módulo estándar |
| class module | 类模块 | 類別模組 | | クラス モジュール | 클래스 모듈 | Klassenmodul | módulo de clase |
| form (of a macro project) | 窗体 | 表單 | | フォーム | 폼 | Formular | formulario |
| project (of macros) | 工程 | 專案 | | プロジェクト | 프로젝트 | Projekt | proyecto |
| procedure | 过程 | 程序 | | プロシージャ | 프로시저 | Prozedur | procedimiento |
| source (of a program) | 源代码 | 原始程式碼 | | ソース コード | 소스 코드 | Quellcode | código fuente |
| watermark | 水印 | 浮水印 | | 透かし | 워터마크 | Wasserzeichen | marca de agua |
| equation | 公式 | 方程式 | | 数式 | 수식 | Formel | ecuación |
| comment | 批注 | 註解 | | コメント | 메모 | Kommentar | comentario |
| compatibility mode | 兼容模式 | 相容模式 | | 互換モード | 호환 모드 | Kompatibilitätsmodus | modo de compatibilidad |
| password protected | 受密码保护 | 受密碼保護 | | パスワードで保護 | 암호로 보호 | kennwortgeschützt | protegido con contraseña |
| damaged | 已损坏 | 已損毀 | | 破損 | 손상됨 | beschädigt | dañado |
| session | 会话 | 工作階段 | | セッション | 세션 | Sitzung | sesión |
| request (to a server) | 请求 | 要求 | | 要求 | 요청 | Anforderung | solicitud |
| server | 服务器 | 伺服器 | | サーバー | 서버 | Server | servidor |
| browser storage | 浏览器存储空间 | 瀏覽器儲存空間 | | ブラウザーのストレージ | 브라우저 저장소 | Browserspeicher | almacenamiento del navegador |
| access (to a document) | 访问 | 存取 | | アクセス | 액세스 | Zugriff | acceso |
| limit | 上限 | 上限 | | 上限 | 제한 | Limit | límite |

## Sheets

| English | `zh-CN` | `zh-TW` | `zh-HK` | `ja` | `ko` | `de` | `es` |
|---|---|---|---|---|---|---|---|
| workbook | 工作簿 | 活頁簿 | | ブック | 통합 문서 | Arbeitsmappe | libro |
| spreadsheet | 电子表格 | 試算表 | | スプレッドシート | 스프레드시트 | Tabelle | hoja de cálculo |
| sheet | 工作表 | 工作表 | | シート | 시트 | Blatt | hoja |
| cell | 单元格 | 儲存格 | | セル | 셀 | Zelle | celda |
| active cell | 活动单元格 | 作用儲存格 | | アクティブ セル | 활성 셀 | aktive Zelle | celda activa |
| tab (of a sheet) | 标签 | 標籤 | | タブ | 탭 | Register | pestaña |
| row | 行 | 列 | | 行 | 행 | Zeile | fila |
| column | 列 | 欄 | | 列 | 열 | Spalte | columna |
| range | 区域 | 範圍 | | 範囲 | 범위 | Bereich | rango |
| selection | 所选内容 | 選取範圍 | | 選択範囲 | 선택 영역 | Auswahl | selección |
| formula | 公式 | 公式 | | 数式 | 수식 | Formel | fórmula |
| dependent formula | 从属公式 | 從屬公式 | | 依存する数式 | 종속 수식 | abhängige Formel | fórmula dependiente |
| formula chain | 公式链 | 公式鏈 | | 数式チェーン | 수식 체인 | Formelkette | cadena de fórmulas |
| batch (of formulas) | 批次 | 批次 | | 一括計算 | 일괄 계산 | Stapel | lote |
| lookup key | 查找值 | 查閱值 | | 検索値 | 찾는 값 | Suchkriterium | valor buscado |
| Boolean | 逻辑值 | 邏輯值 | | 論理値 | 논리값 | Wahrheitswert | valor lógico |
| recalculate | 重新计算 | 重新計算 | | 再計算 | 다시 계산 | neu berechnen | recalcular |
| saved value | 保存的值 | 儲存的值 | | 保存された値 | 저장된 값 | gespeicherter Wert | valor guardado |
| sort | 排序 | 排序 | | 並べ替え | 정렬 | Sortieren | ordenar |
| ascending | 升序 | 遞增 | | 昇順 | 오름차순 | aufsteigend | ascendente |
| descending | 降序 | 遞減 | | 降順 | 내림차순 | absteigend | descendente |
| filter | 筛选 | 篩選 | | フィルター | 필터 | Filter | filtro |
| conditional formatting | 条件格式 | 設定格式化的條件 | | 条件付き書式 | 조건부 서식 | bedingte Formatierung | formato condicional |
| color scale | 色阶 | 色階 | | カラー スケール | 색조 | Farbskala | escala de colores |
| data bar | 数据条 | 資料橫條 | | データ バー | 데이터 막대 | Datenbalken | barra de datos |
| icon set | 图标集 | 圖示集 | | アイコン セット | 아이콘 집합 | Symbolsatz | conjunto de iconos |
| chart | 图表 | 圖表 | | グラフ | 차트 | Diagramm | gráfico |
| sparkline | 迷你图 | 走勢圖 | | スパークライン | 스파크라인 | Sparkline | minigráfico |
| table | 表格 | 表格 | | テーブル | 표 | Tabelle | tabla |
| freeze panes | 冻结窗格 | 凍結窗格 | | ウィンドウ枠の固定 | 틀 고정 | Fenster fixieren | inmovilizar paneles |
| hyperlink | 超链接 | 超連結 | | ハイパーリンク | 하이퍼링크 | Link | hipervínculo |
| header (of a row or column) | 标题 | 標題 | | 見出し | 머리글 | Überschrift | encabezado |
| header row (of data) | 标题行 | 標題列 | | 見出し行 | 머리글 행 | Überschriftenzeile | fila de encabezado |
| totals row | 汇总行 | 合計列 | | 集計行 | 요약 행 | Ergebniszeile | fila de totales |
| Go To | 定位 | 到 | | ジャンプ | 이동 | Gehe zu | Ir a |
| sort level | 条件 | 層級 | | レベル | 기준 | Ebene | nivel |
| condition | 条件 | 條件 | | 条件 | 조건 | Bedingung | condición |
| operator (of a condition) | 运算符 | 運算子 | | 演算子 | 연산자 | Operator | operador |
| period (of dates) | 期间 | 期間 | | 期間 | 기간 | Zeitraum | período |
| case sensitive | 区分大小写 | 區分大小寫 | | 大文字と小文字を区別する | 대/소문자 구분 | Groß-/Kleinschreibung beachten | distinguir mayúsculas de minúsculas |
| select all | 全选 | 全選 | | すべて選択 | 모두 선택 | Alles auswählen | seleccionar todo |
| blanks (in a filter list) | (空白) | (空格) | | (空白セル) | (필드 값 없음) | (Leere) | (Vacías) |
| wildcard | 通配符 | 萬用字元 | | ワイルドカード | 와일드카드 | Platzhalterzeichen | carácter comodín |
| fit (a column to its content) | 自动调整 | 自動調整 | | 自動調整 | 자동 맞춤 | automatisch anpassen | autoajustar |
| width | 宽度 | 寬度 | | 幅 | 너비 | Breite | ancho |
| height | 高度 | 高度 | | 高さ | 높이 | Höhe | alto |
| pixel | 像素 | 像素 | | ピクセル | 픽셀 | Pixel | píxel |
| merged cells | 合并单元格 | 合併儲存格 | | 結合セル | 병합된 셀 | verbundene Zellen | celdas combinadas |
| array formula | 数组公式 | 陣列公式 | | 配列数式 | 배열 수식 | Matrixformel | fórmula de matriz |
| hidden | 隐藏 | 隱藏 | | 非表示 | 숨김 | ausgeblendet | oculto |
| series (of a chart) | 系列 | 數列 | | 系列 | 계열 | Datenreihe | serie |
| category (of a chart) | 类别 | 類別 | | 項目 | 항목 | Kategorie | categoría |
| stacked (chart) | 堆积 | 堆疊 | | 積み上げ | 누적 | gestapelt | apilado |
| placeholder | 占位符 | 預留位置 | | プレースホルダー | 자리 표시자 | Platzhalter | marcador de posición |
| memory | 内存 | 記憶體 | | メモリ | 메모리 | Arbeitsspeicher | memoria |

## Pivots

| English | `zh-CN` | `zh-TW` | `zh-HK` | `ja` | `ko` | `de` | `es` |
|---|---|---|---|---|---|---|---|
| PivotTable | 数据透视表 | 樞紐分析表 | | ピボットテーブル | 피벗 테이블 | PivotTable | tabla dinámica |
| field | 字段 | 欄位 | | フィールド | 필드 | Feld | campo |
| field list | 字段列表 | 欄位清單 | | フィールド リスト | 필드 목록 | Feldliste | lista de campos |
| row area | 行区域 | 列區域 | | 行エリア | 행 영역 | Zeilenbereich | área de filas |
| value area | 值区域 | 值區域 | | 値エリア | 값 영역 | Wertebereich | área de valores |
| group | 组合 | 組成群組 | | グループ化 | 그룹 | Gruppieren | agrupar |
| ungroup | 取消组合 | 取消群組 | | グループ解除 | 그룹 해제 | Gruppierung aufheben | desagrupar |
| subtotal | 分类汇总 | 小計 | | 小計 | 부분합 | Teilergebnis | subtotal |
| grand total | 总计 | 總計 | | 総計 | 총합계 | Gesamtergebnis | total general |
| refresh | 刷新 | 重新整理 | | 更新 | 새로 고침 | Aktualisieren | actualizar |
| slicer | 切片器 | 交叉分析篩選器 | | スライサー | 슬라이서 | Datenschnitt | segmentación de datos |
| timeline | 日程表 | 時間表 | | タイムライン | 시간 표시 막대 | Zeitachse | escala de tiempo |
| all periods (timeline) | 所有期间 | 所有週期 | | すべての期間 | 모든 기간 | Alle Zeiträume | todos los períodos |
| column area | 列区域 | 欄區域 | | 列エリア | 열 영역 | Spaltenbereich | área de columnas |
| report filter | 报表筛选 | 報表篩選 | | レポート フィルター | 보고서 필터 | Berichtsfilter | filtro de informe |
| label filter | 标签筛选 | 標籤篩選 | | ラベル フィルター | 레이블 필터 | Beschriftungsfilter | filtro de etiqueta |
| value filter | 值筛选 | 值篩選 | | 値フィルター | 값 필터 | Wertefilter | filtro de valor |
| top 10 | 前 10 项 | 前 10 項 | | トップテン | 상위 10 | Top-10 | diez mejores |
| item | 项 | 項目 | | アイテム | 항목 | Element | elemento |
| value field settings | 值字段设置 | 值欄位設定 | | 値フィールドの設定 | 값 필드 설정 | Wertfeldeinstellungen | configuración de campo de valor |
| expand | 展开 | 展開 | | 展開 | 확장 | erweitern | expandir |
| collapse | 折叠 | 摺疊 | | 折りたたむ | 축소 | reduzieren | contraer |
| time level (years, months…) | 时间级别 | 時間層級 | | 時間レベル | 시간 수준 | Zeitebene | nivel de tiempo |
| multi-select | 多选 | 多重選取 | | 複数選択 | 다중 선택 | Mehrfachauswahl | selección múltiple |

## Slideshow

| English | `zh-CN` | `zh-TW` | `zh-HK` | `ja` | `ko` | `de` | `es` |
|---|---|---|---|---|---|---|---|
| slide | 幻灯片 | 投影片 | | スライド | 슬라이드 | Folie | diapositiva |
| slideshow | 幻灯片放映 | 投影片放映 | | スライド ショー | 슬라이드 쇼 | Bildschirmpräsentation | presentación |
| Presenter View | 演示者视图 | 簡報者檢視畫面 | | 発表者ツール | 발표자 보기 | Referentenansicht | vista Moderador |
| speaker notes | 演讲者备注 | 演講者備忘稿 | | ノート | 슬라이드 노트 | Notizen | notas del orador |
| audience | 观众 | 觀眾 | | 聞き手 | 청중 | Publikum | audiencia |
| pointer | 指针 | 指標 | | ポインター | 포인터 | Zeiger | puntero |
| next | 下一张 | 下一張 | | 次へ | 다음 | Weiter | siguiente |
| previous | 上一张 | 上一張 | | 前へ | 이전 | Zurück | anterior |
| present (the button) | 放映 | 放映 | | スライド ショー | 슬라이드 쇼 | Präsentieren | presentar |
| from beginning | 从头开始 | 從首張投影片 | | 最初から | 처음부터 | Von Beginn an | desde el principio |
| from current slide | 从当前幻灯片开始 | 從目前投影片 | | 現在のスライドから | 현재 슬라이드부터 | Ab aktueller Folie | desde la diapositiva actual |
| end show | 结束放映 | 結束放映 | | スライド ショーの終了 | 쇼 마침 | Präsentation beenden | finalizar presentación |
| audience view | 观众视图 | 觀眾檢視 | | 聞き手用の画面 | 청중 보기 | Publikumsansicht | vista de la audiencia |
| presenter window | 演示者窗口 | 簡報者視窗 | | 発表者ツールのウィンドウ | 발표자 창 | Referentenfenster | ventana del moderador |
| timer | 计时器 | 計時器 | | タイマー | 타이머 | Timer | temporizador |
| elapsed time | 已用时间 | 經過時間 | | 経過時間 | 경과 시간 | verstrichene Zeit | tiempo transcurrido |
| build (the next step of an animated slide) | 动画 | 動畫 | | アニメーション | 애니메이션 | Animation | animación |
| effect | 效果 | 效果 | | 効果 | 효과 | Effekt | efecto |
| trigger | 触发器 | 觸發程序 | | トリガー | 트리거 | Trigger | desencadenador |
| shape | 形状 | 圖案 | | 図形 | 도형 | Form | forma |
| screen | 屏幕 | 螢幕 | | 画面 | 화면 | Bildschirm | pantalla |
| display (a second one) | 显示器 | 顯示器 | | ディスプレイ | 디스플레이 | Bildschirm | pantalla |
| full screen | 全屏 | 全螢幕 | | 全画面表示 | 전체 화면 | Vollbild | pantalla completa |
| assistant | 助手 | 助理 | | アシスタント | 어시스턴트 | Assistent | asistente |

## Assistant

| English | `zh-CN` | `zh-TW` | `zh-HK` | `ja` | `ko` | `de` | `es` |
|---|---|---|---|---|---|---|---|
| message | 消息 | 訊息 | | メッセージ | 메시지 | Nachricht | mensaje |
| conversation | 对话 | 對話 | | 会話 | 대화 | Unterhaltung | conversación |
| send | 发送 | 傳送 | | 送信 | 보내기 | Senden | enviar |
| stop | 停止 | 停止 | | 停止 | 중지 | Beenden | detener |
| outline (of a document) | 大纲 | 大綱 | | アウトライン | 개요 | Gliederung | esquema |
| presentation (the file) | 演示文稿 | 簡報 | | プレゼンテーション | 프레젠테이션 | Präsentation | presentación |
| tool | 工具 | 工具 | | ツール | 도구 | Werkzeug | herramienta |
| step | 步骤 | 步驟 | | 手順 | 단계 | Schritt | paso |

## Accents

The seven accents are names, so they are translated as names: by meaning in Chinese, German and Spanish, by sound in
Japanese and Korean.

| English | `zh-CN` | `zh-TW` | `zh-HK` | `ja` | `ko` | `de` | `es` |
|---|---|---|---|---|---|---|---|
| Precision Red | 精密红 | 精密紅 | | プレシジョン レッド | 프리시전 레드 | Präzisionsrot | Rojo precisión |
| Precision Blue | 精密蓝 | 精密藍 | | プレシジョン ブルー | 프리시전 블루 | Präzisionsblau | Azul precisión |
| Wafer Silver | 晶圆银 | 晶圓銀 | | ウエハー シルバー | 웨이퍼 실버 | Wafersilber | Plata oblea |
| Forest Jade | 森林翠玉 | 森林翠玉 | | フォレスト ジェイド | 포레스트 제이드 | Waldjade | Jade bosque |
| Copper Amber | 铜琥珀 | 銅琥珀 | | カッパー アンバー | 코퍼 앰버 | Kupferbernstein | Ámbar cobre |
| Iris Violet | 鸢尾紫 | 鳶尾紫 | | アイリス バイオレット | 아이리스 바이올렛 | Irisviolett | Violeta iris |
| Circuit Teal | 电路青 | 電路青 | | サーキット ティール | 서킷 틸 | Platinentürkis | Turquesa circuito |
