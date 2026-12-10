from pathlib import Path
import json,re
from docx import Document
from docx.shared import Cm,Pt,RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH,WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT,WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
OUT=Path('output');OUT.mkdir(exist_ok=True)

def fmt(p,indent=True,center=False,bold=False):
 f=p.paragraph_format;f.space_before=Pt(0);f.space_after=Pt(0);f.line_spacing=1.5;f.first_line_indent=Cm(1.25 if indent else 0);f.widow_control=True
 p.alignment=WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.JUSTIFY
 for r in p.runs:r.font.name='Times New Roman';r.font.size=Pt(14);r.bold=bold;r.italic=False
 return p

def para(d,t='',indent=True,center=False,bold=False):return fmt(d.add_paragraph(t),indent,center,bold)
def heading(d,t,level=1,struct=False,new=None):
 p=d.add_paragraph(t,style='Heading '+str(level));fmt(p,not struct,struct,level<3)
 p.alignment=WD_ALIGN_PARAGRAPH.CENTER if struct else WD_ALIGN_PARAGRAPH.LEFT
 p.paragraph_format.keep_with_next=True;p.paragraph_format.keep_together=True
 p.paragraph_format.page_break_before=(level==1 if new is None else new)
 return p

def setup():
 d=Document();s=d.sections[0];s.page_width=Cm(21);s.page_height=Cm(29.7);s.left_margin=Cm(3);s.right_margin=Cm(1.5);s.top_margin=Cm(2);s.bottom_margin=Cm(2);s.footer_distance=Cm(1)
 s.different_first_page_header_footer=True
 for sty in d.styles:
  if sty.type==1:
   sty.font.name='Times New Roman';sty.font.size=Pt(14);sty.font.color.rgb=RGBColor(0,0,0)
   pf=sty.paragraph_format;pf.space_before=Pt(0);pf.space_after=Pt(0);pf.line_spacing=1.5
   sty.element.get_or_add_rPr().append(OxmlElement('w:lang'));sty.element.rPr[-1].set(qn('w:val'),'ru-RU')
 p=s.footer.paragraphs[0];fmt(p,False,True)
 fld=OxmlElement('w:fldSimple');fld.set(qn('w:instr'),'PAGE');p._p.append(fld)
 d.core_properties.author='Милютин Никита Александрович'
 return d

def title(d,team=False):
 lines=['Министерство науки и высшего образования Российской Федерации','ФЕДЕРАЛЬНОЕ ГОСУДАРСТВЕННОЕ АВТОНОМНОЕ ОБРАЗОВАТЕЛЬНОЕ УЧРЕЖДЕНИЕ ВЫСШЕГО ОБРАЗОВАНИЯ','«Национальный исследовательский университет ИТМО»','(Университет ИТМО)']
 for t in lines:para(d,t,False,True)
 para(d,'')
 if not team:
  for t in ['Факультет прикладной информатики','Образовательная программа «Мобильные и сетевые технологии»','Направление подготовки 09.03.03 Прикладная информатика']:para(d,t,False)
  para(d,'');para(d,'ОТЧЁТ',False,True,True)
  para(d,'о производственной, технологической\n(проектно-технологической) практике',False,True)
  para(d,'');para(d,'Тема задания: «Разработка параметризированного модуля для быстрого развертывания интеллектуальных поисковых ботов для СМИ»',False)
  para(d,'');para(d,'Обучающийся: Милютин Никита Александрович, К3339',False)
  para(d,'Руководитель практики от университета: Харитонов Антон Юрьевич, к.т.н., доцент ФПИН',False)
  para(d,'Куратор практики от университета: Улизько Максим Валерьевич, инженер ФПИН',False)
 else:
  for _ in range(3):para(d,'')
  para(d,'ОТЧЁТ\nПО ПРАКТИЧЕСКОЙ РАБОТЕ № 7',False,True,True)
  para(d,'по теме:\n«Разработка технического задания на разработку программного обеспечения»',False,True)
  for _ in range(3):para(d,'')
  para(d,'Преподаватель: Валитова Ю. О.',False)
  para(d,'____________________\nподпись, дата',False)
 for _ in range(1 if not team else 3):para(d,'')
 para(d,'Санкт-Петербург\n2026',False,True)
 if team:
  heading(d,'СПИСОК ИСПОЛНИТЕЛЕЙ',struct=True)
  for n in ['Малахов А. В.','Милютин Н. А.','Люсин Д. В.']:
   para(d,'Студент гр. К3339 — '+n,False);para(d,'');para(d,'____________________\nподпись, дата',False);para(d,'')
 # TOC heading excluded from outline
 p=para(d,'СОДЕРЖАНИЕ',False,True,True);p.paragraph_format.page_break_before=True;p.paragraph_format.keep_with_next=True
 p=para(d,'',False)
 p.add_run('[[TOC]]')

def fix(t):
 for a,b in {'веббраузера':'веб-браузера','вебприложениями':'веб-приложениями','сдачиприёмки':'сдачи-приёмки','Санкт- Петербург':'Санкт-Петербург','интернет- СМИ':'интернет-СМИ','интернетиздание':'интернет-издание','вебаналитики':'веб-аналитики','вебтрафика':'веб-трафика','клиентсерверной':'клиент-серверной'}.items():t=t.replace(a,b)
 return t

# Individual report
r=json.loads(Path('tmp/report2.json').read_text());old=json.loads(Path('tmp/report.json').read_text())
d=setup();title(d)
heading(d,'ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ',struct=True)
terms=r[1:28]
for t in sorted(terms,key=lambda t:(not bool(re.match('[А-Яа-я]',t)),t.casefold())):
 t=t.replace('Huggin face','Hugging Face').replace(' − ',' — ').replace(' – ',' — ').replace(' - ',' — ').replace('программно−аппаратная','программно-аппаратная')
 pp=para(d,t.rstrip('.'),False)
 if t.startswith('API '):pp.paragraph_format.page_break_before=True
for i,t in enumerate(r[28:79],28):
 if i==46:continue
 if i==45:t+=' '+r[46];t=t.rstrip('.')+' [1].'
 if i==47:t=t.rstrip('.')+' [2].'
 if i==69:
  for txt in old[68:71]:para(d,txt)
  continue
 if i==67:t+='.'
 t=t.replace('3.1 Парсер гугль таблиц','3.1 Парсер таблиц Google').replace('3.3. Оборачивание в бота и деплой бэкэнда','3.3 Интеграция с ботом и развёртывание серверной части').replace('4 Унификация системы и процесс подключения новых СМИ','4 Унификация системы и процесс подключения новых средств массовой информации')
 t=t.replace('Результаты представлены в Приложении 1.','Пример запроса приведён в приложении А (листинг А.1).').replace('Результаты представлены в Приложении 2.','Примеры работы бота приведены в приложении Б (рисунки Б.1 и Б.2).')
 if t in ['ВВЕДЕНИЕ','ЗАКЛЮЧЕНИЕ']:heading(d,t,struct=True)
 elif re.match(r'^\d+(?:\.\d+)*\.? [А-Я]',t):
  level=t.split()[0].rstrip('.').count('.')+1;heading(d,t.rstrip('.'),level)
 else:
  pp=para(d,t)
  if i==35:pp.paragraph_format.keep_together=True
heading(d,'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ',struct=True)
para(d,'1. Исследование моделей для векторизации от X5TECH. — Текст : электронный // Habr : [сайт]. — URL: https://habr.com/ru/companies/X5Tech/articles/845398/ (дата обращения: 10.02.2025).')
para(d,'2. Лидерборд многоязычных моделей для векторизации. — Текст : электронный // Hugging Face : [сайт]. — URL: https://huggingface.co/spaces/mteb/leaderboard (дата обращения: 10.02.2025).')
heading(d,'ПРИЛОЖЕНИЕ А\nЗапрос для гибридного поиска и ранжирования',struct=True)
para(d,'В листинге А.1 приведён пример запроса для объединения результатов векторного и полнотекстового поиска.')
p=para(d,'Листинг А.1 — Запрос для поиска и ранжирования',False);p.alignment=WD_ALIGN_PARAGRAPH.LEFT;p.paragraph_format.keep_with_next=True;p.paragraph_format.line_spacing=1
code='''WITH
  -- Шаг 0: Получаем коэффициент K для формулы RRF
  -- из настроек
  config AS (
    SELECT rrf_k FROM hybrid_settings
    WHERE editorial_id = $1
  ),

  -- Шаг 1: Векторный поиск (VSS)
  vss_results AS (
    SELECT
      id,
      (embedding <=> $2) AS distance,
      -- Косинусное расстояние; ранг 1 — самый близкий
      ROW_NUMBER() OVER (ORDER BY (embedding <=> $2))
        AS rank
    FROM articles
    WHERE editorial_id = $1
    LIMIT 50
  ),

  -- Шаг 2: Полнотекстовый поиск (FTS)
  fts_results AS (
    SELECT
      id,
      ROW_NUMBER() OVER () AS rank
      -- Присваиваем ранг по релевантности
    FROM articles
    WHERE
      editorial_id = $1
      AND search_vector @@
        websearch_to_tsquery('russian', $3)
    ORDER BY ts_rank(search_vector,
      websearch_to_tsquery('russian', $3)) DESC
    LIMIT 50
  ),

  -- Шаг 3: RRF (Reciprocal Rank Fusion)
  -- Объединение результатов
  rrf_results AS (
    SELECT id, 1.0 / ((SELECT rrf_k FROM config) + rank)
      AS rrf_score FROM vss_results
    -- Объединяем списки, сохраняя дубликаты id,
    -- чтобы сложить очки
    UNION ALL
    SELECT id, 1.0 / ((SELECT rrf_k FROM config) + rank)
      AS rrf_score FROM fts_results
  )

-- Шаг 4: Финальная выборка
SELECT
  a.url,
  a.title,
  -- Суммируем очки за каждый метод поиска
  SUM(rrf.rrf_score) AS final_score
FROM rrf_results rrf
JOIN articles a ON a.id = rrf.id
GROUP BY
  a.id, a.url, a.title
ORDER BY
  final_score DESC -- Сортируем по итоговым очкам
LIMIT $4;'''
for line in code.splitlines():
 p=para(d,line,False);p.alignment=WD_ALIGN_PARAGRAPH.LEFT;p.paragraph_format.widow_control=False
 for run in p.runs:run.font.name='Liberation Mono';run.font.size=Pt(12)
heading(d,'ПРИЛОЖЕНИЕ Б\nПримеры работы поискового бота',struct=True)
for n,org in [(22,'Frank Media'),(23,'РБК')]:
 if n==23:d.add_page_break()
 p=para(d,f'Пример работы бота для {org} представлен на рисунке Б.{n-21}.');p.paragraph_format.keep_with_next=True
 p=para(d,'',False,True);p.paragraph_format.keep_with_next=True
 p.add_run().add_picture(str(next(Path('tmp/pdfs').glob(f'image-{n}-0.*'))),height=Cm(19.2))
 p=para(d,f'Рисунок Б.{n-21} — Пример работы с ботом для {org}',False,True);p.paragraph_format.line_spacing=1

d.save(OUT/'Отчёт_Милютин_оформленный.docx')

def table(d,title,rows,widths,chunks):
 for ci,(start,end) in enumerate(chunks):
  # A separate page for each part keeps continuations and headers together.
  if ci: d.add_page_break()
  p=para(d,('Таблица '+title if ci==0 else 'Продолжение таблицы '+title.split(' — ')[0]),False);p.alignment=WD_ALIGN_PARAGRAPH.LEFT;p.paragraph_format.line_spacing=1;p.paragraph_format.keep_with_next=True
  tab=d.add_table(rows=1,cols=len(widths));tab.alignment=WD_TABLE_ALIGNMENT.CENTER;tab.autofit=False
  for col,w in zip(tab.columns,widths):col.width=Cm(w)
  for cell,w in zip(tab.rows[0].cells,widths):cell.width=Cm(w)
  for j,t in enumerate(rows[0]):
   cell=tab.rows[0].cells[j];cell.text=t;cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
   for p in cell.paragraphs:fmt(p,False,True)
  trPr=tab.rows[0]._tr.get_or_add_trPr();trPr.append(OxmlElement('w:tblHeader'))
  for data in rows[start:end]:
   cells=tab.add_row().cells
   for cell,w,t in zip(cells,widths,data):
    cell.width=Cm(w);cell.text=t;cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.TOP
    for p in cell.paragraphs:fmt(p,False);p.alignment=WD_ALIGN_PARAGRAPH.LEFT
   tab.rows[-1]._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
  borders=OxmlElement('w:tblBorders')
  for name in ['top','left','bottom','right','insideH','insideV']:
   el=OxmlElement('w:'+name);el.set(qn('w:val'),'single');el.set(qn('w:sz'),'4');el.set(qn('w:color'),'000000');borders.append(el)
  tab._tbl.tblPr.append(borders)
  for row in tab.rows[:-1]:
   for cell in row.cells:
    for pp in cell.paragraphs:pp.paragraph_format.keep_with_next=True
  # no extra paragraph spacing after table

tables={
51:('1 — Вопросы и ответы по системе',[8,8.5],[
['Вопрос','Ответ'],
['Для чего создаётся система?','Для анализа статистики интернет-СМИ и визуализации аналитических данных.'],
['Кто является пользователями системы?','Гости, обычные пользователи и администраторы.'],
['Какие функции выполняет пользователь?','Поиск СМИ, просмотр графиков, анализ исторических данных, сравнение изданий.'],
['Какие функции выполняет администратор?','Управление СМИ, обновление статистики, управление пользователями.'],
['Какие данные хранит система?','Информацию о СМИ, статистику, исторические данные и данные пользователей.'],
['Какие графики должны поддерживаться?','Графики посещаемости, популярности и активности аудитории.'],
['Какие технологии предполагаются?','FastAPI, React, PostgreSQL, Docker.'],
['Какие требования к производительности?','Загрузка страниц не более 2 секунд, поддержка 100+ одновременных пользователей.'],
['Какие меры безопасности используются?','HTTPS, JWT-аутентификация, хэширование паролей, защита от инъекций.'],
['Нужна ли мобильная версия?','Да, адаптивный дизайн обязателен.'],
['Каков планируемый срок разработки?','6 месяцев — с июня по декабрь 2026 года.'],
['Требуется ли экспорт данных?','Да, экспорт в формате CSV для дальнейшей обработки.'],
['Как будет пополняться база СМИ?','Администраторами вручную и через импорт данных.'],
['Предусмотрен ли гостевой доступ?','Да, базовая статистика доступна без регистрации.']],[(1,8),(8,15)]),
81:('2 — Анализ аналогов',[3.4,4.4,4.3,4.4],[
['Название','Описание','Сильные стороны','Слабые стороны'],
['Similarweb','Платформа анализа посещаемости сайтов с глобальным охватом','Подробная аналитика, удобные графики, сравнение сайтов','Большинство данных платно, нет фокуса на российских СМИ'],
['Google Analytics','Сервис аналитики веб-трафика для владельцев сайтов','Широкий набор инструментов, бесплатный базовый доступ','Требует установки на сайт, сложный интерфейс, не подходит для анализа чужих ресурсов'],
['LiveInternet','Сервис статистики российских сайтов с открытым рейтингом','Открытые данные, простота, ориентация на рунет','Устаревший интерфейс, нет истории данных, ограниченная аналитика'],
['Яндекс.Радар','Сервис анализа аудитории российских интернет-ресурсов','Актуальные данные по рунету, авторитетный источник','Ограниченный набор данных, нет возможности сравнения произвольных изданий'],
['SemRush','Профессиональная SEO-платформа с модулем анализа трафика','Детальная аналитика, множество инструментов','Высокая стоимость, избыточный функционал для анализа СМИ']],[(1,4),(4,6)]),
95:('3 — Систематизация требований',[5.3,11.2],[
['Категория','Требования'],
['Функциональные','Регистрация и авторизация, поиск СМИ, просмотр карточки издания, графики статистики, исторические данные, фильтрация по периодам, сравнение СМИ, избранное, экспорт CSV, административная панель'],
['Нефункциональные','Загрузка страниц до 2 с, поддержка 100+ пользователей, доступность 99%, адаптивный дизайн, масштабируемость архитектуры'],
['Безопасность','HTTPS, JWT-аутентификация, хэширование паролей, защита от SQL-инъекций и XSS, журнал действий администраторов'],
['Технические','FastAPI (backend), React (frontend), PostgreSQL (СУБД), Docker (контейнеризация), REST API'],
['Данные','Хранение каталога СМИ, исторической статистики посещаемости, пользовательских профилей и журналов действий'],
['Правовые','Соответствие ФЗ-152 «О персональных данных», хранение минимально необходимых данных о пользователях']],[(1,7)]),
180:('А.1 — Требования к персоналу',[5.5,3.2,7.8],[
['Роль','Количество','Квалификация'],['Системный администратор','1','Опыт администрирования Linux-серверов и Docker'],['Администратор системы','1–2','Базовые навыки работы с веб-приложениями'],['Аналитик данных','1','Навыки работы с аналитическими системами и SQL']],[(1,4)]),
269:('А.2 — Минимальная конфигурация сервера',[8,8.5],[
['Компонент','Конфигурация'],['Сервер приложений (backend + frontend)','4 vCPU, 8 ГБ RAM'],['Сервер базы данных','4 vCPU, 8 ГБ RAM'],['Дисковое пространство (SSD)','100 ГБ'],['Сетевой канал','100 Мбит/с'],['Операционная система','Ubuntu 22.04 LTS или аналог']],[(1,6)]),
272:('А.3 — Требования к интеграциям',[8,8.5],[
['Внешняя система','Назначение'],['API или открытый рейтинг статистики (LiveInternet и др.)','Получение аналитических данных посещаемости'],['SMTP Email-сервис','Отправка уведомлений и писем восстановления пароля'],['Сервис получения фавиконов (Google Favicon API)','Отображение иконок сайтов в каталоге']],[(1,4)]),
289:('А.4 — Состав и содержание работ',[1,4.8,4.5,6.2],[
['№','Этап','Срок','Результат'],['1','Проектирование системы','Июнь 2026','Архитектура, схема БД, макеты интерфейса'],['2','Разработка backend','Июль 2026','REST API, модели данных, миграции'],['3','Разработка frontend','Август 2026','Пользовательский интерфейс'],['4','Интеграция модулей','Сентябрь 2026','Единая работающая система'],['5','Тестирование','Октябрь 2026','Исправленные ошибки, отчёт о тестировании'],['6','Ввод в эксплуатацию','Ноябрь–декабрь 2026','Развёртывание, обучение персонала']],[(1,7)])}

g=json.loads(Path('tmp/team.json').read_text())
d=setup();d.core_properties.author='Малахов А. В.; Милютин Н. А.; Люсин Д. В.';title(d,True)
skips={52,82,96,104,105,106,107,122,181,290}
# Complete bibliographic entries, preserving original metadata.
refs=[]
for t in g[328:]:
 if re.match(r'^\d\. ',t):refs.append(t)
 else:refs[-1]+=' '+t
refs=[t.replace('www. ','www.').replace('liveinternet. ru','liveinternet.ru').replace('yandex. ru','yandex.ru') for t in refs]
for i,t in enumerate(g[:328]):
 if i in skips:continue
 if i==121:t+=' '+g[122]
 if i==0:
  # Source citations for the standards used by the report.
  pass
 if i in tables:
  label,widths,rows,chunks=tables[i]
  prev=d.paragraphs[-1]
  if prev.style.name.startswith('Heading'):prev=para(d,'Сведения представлены в таблице '+label.split(' — ')[0]+'.')
  else:prev.add_run(' Сведения представлены в таблице '+label.split(' — ')[0]+'.')
  prev.paragraph_format.keep_with_next=True
  table(d,label,rows,widths,chunks);continue
 if i==103:
  heading(d,'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ',struct=True)
  for ref in refs:para(d,ref)
  heading(d,'ПРИЛОЖЕНИЕ А\nТехническое задание на создание автоматизированной системы «Система аналитики интернет-СМИ»',struct=True)
  para(d,g[107]+' [1].')
  continue
 if i==327:
  heading(d,'А.9 Источники разработки',2,new=True)
  for n,tref in enumerate(refs,1):
   # In-appendix reference list preserves the original section while full records are in bibliography.
   txt=tref.split('. ',1)[1]
   para(d,f'{n}) '+txt.split(' — ')[0].rstrip('.')+f' [{n}].')
  continue
 t=fix(t)
 # Add source and appendix cross-references, without changing technical claims.
 if i==7:t+=' Требования сформированы с учётом ГОСТ 34.602-2020 [1] и ГОСТ 19.201-78 [2].'
 if 'Безопасное хранение персональных данных в соответствии с ФЗ-152.' in t:t=t.replace('ФЗ-152.','ФЗ-152 [3].')
 if i==80:t+=' Сведения о Similarweb, LiveInternet и Яндекс.Радар приведены в источниках [4–6].'
 if i==102:t+=' Текст технического задания приведён в приложении А.'
 if i==254:t=t.rstrip('.')+' [7].'
 if i==259:t=t.rstrip('.')+' [8].'
 if i==262:t=t.rstrip('.')+' [9].'
 if i>103:
  t=re.sub(r'разделе (\d+(?:\.\d+)*)',r'разделе А.\1',t)
  t=re.sub(r'раздела (\d+(?:\.\d+)*)',r'раздела А.\1',t)
 if t=='ЗАКЛЮЧЕНИЕ':heading(d,t,struct=True);continue
 m=re.match(r'^(\d+(?:\.\d+)+) (.*)',t)
 main=i in [0,108,133,143,160,288,291,307,316]
 if m or main:
  if main:
   num,rest=t.split(' ',1);num=num.rstrip('.');depth=1
  else:num,rest=m.groups();depth=num.count('.')+1
  if i>103:
   num='А.'+num
   # Appendix's top sections have their own pages, nested headings remain inline.
   heading(d,num+' '+rest,min(depth+1,4),new=(depth==1 and i!=108))
  else:heading(d,num+' '+rest,depth)
 else:
  t=re.sub(r'^(\d+)\. ',r'\1) ',t)
  pp=para(d,t)
  if i==102:pp.paragraph_format.keep_together=True
d.save(OUT/'ТЗ_команды_оформленное.docx')
