# مكتبة pptx2md للغة APL

مكتبة pptx2md للغة APL. كلمات عربية للغة APL تلف حزمة Python الحقيقية `pptx2md`.

## التثبيت

```
عمار مكتبة تحميل pptx2md
```

أو من داخل مشروعك:

```apl
استورد pptx2md
```

## الاستخدام

المكتبة بتلف حزمة Python اسمها `pptx2md`، فلازم تكون متسطبة:

```
pip install pptx2md
```

## الكلمات اللي بتضيفها

**115 عنصراً عربياً** (الدوال: 115، الثوابت: 0).

| الكلمة | تقابل في Python | النوع |
|---|---|---|
| `بتكس_2_مد_أنواع_أساس_يليمينت` | `pptx2md.types.BaseElement` | دالة |
| `بتكس_2_مد_أنواع_باراجراف_يليمينت` | `pptx2md.types.ParagraphElement` | دالة |
| `بتكس_2_مد_أنواع_بارسيد_بريسينتاتيون` | `pptx2md.types.ParsedPresentation` | دالة |
| `بتكس_2_مد_أنواع_بوسيتيون` | `pptx2md.types.Position` | دالة |
| `بتكس_2_مد_أنواع_تابل_يليمينت` | `pptx2md.types.TableElement` | دالة |
| `بتكس_2_مد_أنواع_تيتل_يليمينت` | `pptx2md.types.TitleElement` | دالة |
| `بتكس_2_مد_أنواع_جينيرال_سليد` | `pptx2md.types.GeneralSlide` | دالة |
| `بتكس_2_مد_أنواع_سليد_نوع` | `pptx2md.types.SlideType` | دالة |
| `بتكس_2_مد_أنواع_قائمة_عنصر_يليمينت` | `pptx2md.types.ListItemElement` | دالة |
| `بتكس_2_مد_أنواع_كونفيرسيون_إعداد` | `pptx2md.types.ConversionConfig` | دالة |
| `بتكس_2_مد_أنواع_مولتي_كولومن_سليد` | `pptx2md.types.MultiColumnSlide` | دالة |
| `بتكس_2_مد_أنواع_نص_ستيل` | `pptx2md.types.TextStyle` | دالة |
| `بتكس_2_مد_أنواع_نص_شغّل` | `pptx2md.types.TextRun` | دالة |
| `بتكس_2_مد_أنواع_يليمينت_نوع` | `pptx2md.types.ElementType` | دالة |
| `بتكس_2_مد_أنواع_يماج_يليمينت` | `pptx2md.types.ImageElement` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير` | `pptx2md.outputter.Formatter` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_أغلق` | `pptx2md.outputter.Formatter.close` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_اكتب` | `pptx2md.outputter.Formatter.write` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_اوتبوت` | `pptx2md.outputter.Formatter.output` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_بوت_بارا` | `pptx2md.outputter.Formatter.put_para` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_بوت_تابل` | `pptx2md.outputter.Formatter.put_table` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_بوت_تيتل` | `pptx2md.outputter.Formatter.put_title` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_بوت_قائمة` | `pptx2md.outputter.Formatter.put_list` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_بوت_قائمة_فوتير` | `pptx2md.outputter.Formatter.put_list_footer` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_بوت_قائمة_هيدير` | `pptx2md.outputter.Formatter.put_list_header` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_بوت_هيدير` | `pptx2md.outputter.Formatter.put_header` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_بوت_يماج` | `pptx2md.outputter.Formatter.put_image` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_جلب_اكسينت` | `pptx2md.outputter.Formatter.get_accent` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_جلب_سترونج` | `pptx2md.outputter.Formatter.get_strong` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_جلب_فورماتيد_رونس` | `pptx2md.outputter.Formatter.get_formatted_runs` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_جلب_كولوريد` | `pptx2md.outputter.Formatter.get_colored` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_جلب_هيبيرلينك` | `pptx2md.outputter.Formatter.get_hyperlink` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_جلب_يسكابيد` | `pptx2md.outputter.Formatter.get_escaped` | دالة |
| `بتكس_2_مد_اوتبوتير_فورماتير_فلوش` | `pptx2md.outputter.Formatter.flush` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير` | `pptx2md.outputter.QuartoFormatter` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_اوتبوت` | `pptx2md.outputter.QuartoFormatter.output` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_بارا` | `pptx2md.outputter.QuartoFormatter.put_para` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_تابل` | `pptx2md.outputter.QuartoFormatter.put_table` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_تيتل` | `pptx2md.outputter.QuartoFormatter.put_title` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_قائمة` | `pptx2md.outputter.QuartoFormatter.put_list` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_هيدير` | `pptx2md.outputter.QuartoFormatter.put_header` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_يماج` | `pptx2md.outputter.QuartoFormatter.put_image` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_جلب_اكسينت` | `pptx2md.outputter.QuartoFormatter.get_accent` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_جلب_سترونج` | `pptx2md.outputter.QuartoFormatter.get_strong` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_جلب_كولوريد` | `pptx2md.outputter.QuartoFormatter.get_colored` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_جلب_هيبيرلينك` | `pptx2md.outputter.QuartoFormatter.get_hyperlink` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_جلب_يسكابيد` | `pptx2md.outputter.QuartoFormatter.get_escaped` | دالة |
| `بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_يسك_ريبل` | `pptx2md.outputter.QuartoFormatter.esc_repl` | دالة |
| `بتكس_2_مد_اوتبوتير_مادوكو_فورماتير` | `pptx2md.outputter.MadokoFormatter` | دالة |
| `بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_بوت_بارا` | `pptx2md.outputter.MadokoFormatter.put_para` | دالة |
| `بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_بوت_تيتل` | `pptx2md.outputter.MadokoFormatter.put_title` | دالة |
| `بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_بوت_قائمة` | `pptx2md.outputter.MadokoFormatter.put_list` | دالة |
| `بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_بوت_يماج` | `pptx2md.outputter.MadokoFormatter.put_image` | دالة |
| `بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_جلب_اكسينت` | `pptx2md.outputter.MadokoFormatter.get_accent` | دالة |
| `بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_جلب_سترونج` | `pptx2md.outputter.MadokoFormatter.get_strong` | دالة |
| `بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_جلب_كولوريد` | `pptx2md.outputter.MadokoFormatter.get_colored` | دالة |
| `بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_جلب_هيبيرلينك` | `pptx2md.outputter.MadokoFormatter.get_hyperlink` | دالة |
| `بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_جلب_يسكابيد` | `pptx2md.outputter.MadokoFormatter.get_escaped` | دالة |
| `بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_يسك_ريبل` | `pptx2md.outputter.MadokoFormatter.esc_repl` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير` | `pptx2md.outputter.MarkdownFormatter` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_بوت_بارا` | `pptx2md.outputter.MarkdownFormatter.put_para` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_بوت_تابل` | `pptx2md.outputter.MarkdownFormatter.put_table` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_بوت_تيتل` | `pptx2md.outputter.MarkdownFormatter.put_title` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_بوت_قائمة` | `pptx2md.outputter.MarkdownFormatter.put_list` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_بوت_يماج` | `pptx2md.outputter.MarkdownFormatter.put_image` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_جلب_اكسينت` | `pptx2md.outputter.MarkdownFormatter.get_accent` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_جلب_سترونج` | `pptx2md.outputter.MarkdownFormatter.get_strong` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_جلب_كولوريد` | `pptx2md.outputter.MarkdownFormatter.get_colored` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_جلب_هيبيرلينك` | `pptx2md.outputter.MarkdownFormatter.get_hyperlink` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_جلب_يسكابيد` | `pptx2md.outputter.MarkdownFormatter.get_escaped` | دالة |
| `بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_يسك_ريبل` | `pptx2md.outputter.MarkdownFormatter.esc_repl` | دالة |
| `بتكس_2_مد_اوتبوتير_ويكي_فورماتير` | `pptx2md.outputter.WikiFormatter` | دالة |
| `بتكس_2_مد_اوتبوتير_ويكي_فورماتير_بوت_بارا` | `pptx2md.outputter.WikiFormatter.put_para` | دالة |
| `بتكس_2_مد_اوتبوتير_ويكي_فورماتير_بوت_تيتل` | `pptx2md.outputter.WikiFormatter.put_title` | دالة |
| `بتكس_2_مد_اوتبوتير_ويكي_فورماتير_بوت_قائمة` | `pptx2md.outputter.WikiFormatter.put_list` | دالة |
| `بتكس_2_مد_اوتبوتير_ويكي_فورماتير_بوت_يماج` | `pptx2md.outputter.WikiFormatter.put_image` | دالة |
| `بتكس_2_مد_اوتبوتير_ويكي_فورماتير_جلب_اكسينت` | `pptx2md.outputter.WikiFormatter.get_accent` | دالة |
| `بتكس_2_مد_اوتبوتير_ويكي_فورماتير_جلب_سترونج` | `pptx2md.outputter.WikiFormatter.get_strong` | دالة |
| `بتكس_2_مد_اوتبوتير_ويكي_فورماتير_جلب_كولوريد` | `pptx2md.outputter.WikiFormatter.get_colored` | دالة |
| `بتكس_2_مد_اوتبوتير_ويكي_فورماتير_جلب_هيبيرلينك` | `pptx2md.outputter.WikiFormatter.get_hyperlink` | دالة |
| `بتكس_2_مد_اوتبوتير_ويكي_فورماتير_جلب_يسكابيد` | `pptx2md.outputter.WikiFormatter.get_escaped` | دالة |
| `بتكس_2_مد_اوتبوتير_ويكي_فورماتير_يسك_ريبل` | `pptx2md.outputter.WikiFormatter.esc_repl` | دالة |
| `بتكس_2_مد_بارسير_بارس` | `pptx2md.parser.parse` | دالة |
| `بتكس_2_مد_بارسير_بروسيس_بيكتور` | `pptx2md.parser.process_picture` | دالة |
| `بتكس_2_مد_بارسير_بروسيس_تابل` | `pptx2md.parser.process_table` | دالة |
| `بتكس_2_مد_بارسير_بروسيس_تيتل` | `pptx2md.parser.process_title` | دالة |
| `بتكس_2_مد_بارسير_بروسيس_شابيس` | `pptx2md.parser.process_shapes` | دالة |
| `بتكس_2_مد_بارسير_بروسيس_نص_بلوكس` | `pptx2md.parser.process_text_blocks` | دالة |
| `بتكس_2_مد_بارسير_جلب_نص_رونس` | `pptx2md.parser.get_text_runs` | دالة |
| `بتكس_2_مد_بارسير_هل_اكسينت` | `pptx2md.parser.is_accent` | دالة |
| `بتكس_2_مد_بارسير_هل_تيتل` | `pptx2md.parser.is_title` | دالة |
| `بتكس_2_مد_بارسير_هل_سترونج` | `pptx2md.parser.is_strong` | دالة |
| `بتكس_2_مد_بارسير_هل_قائمة_بلوك` | `pptx2md.parser.is_list_block` | دالة |
| `بتكس_2_مد_بارسير_هل_نص_بلوك` | `pptx2md.parser.is_text_block` | دالة |
| `بتكس_2_مد_بارسير_ونجراوب_شابيس` | `pptx2md.parser.ungroup_shapes` | دالة |
| `بتكس_2_مد_سجل_تقدم_تدفق_هاندلير` | `pptx2md.log.TqdmStreamHandler` | دالة |
| `بتكس_2_مد_سجل_تقدم_تدفق_هاندلير_يميت` | `pptx2md.log.TqdmStreamHandler.emit` | دالة |
| `بتكس_2_مد_سجل_سيتوب_تسجيل` | `pptx2md.log.setup_logging` | دالة |
| `بتكس_2_مد_مولتي_كولومن_اسيجن_شابيس` | `pptx2md.multi_column.assign_shapes` | دالة |
| `بتكس_2_مد_مولتي_كولومن_جلب_مولتي_كولومن_سليد_يف_بريسينت` | `pptx2md.multi_column.get_multi_column_slide_if_present` | دالة |
| `بتكس_2_مد_مولتي_كولومن_ف` | `pptx2md.multi_column.f` | دالة |
| `بتكس_2_مد_مولتي_كولومن_ف_جاوس_1` | `pptx2md.multi_column.f_gauss1` | دالة |
| `بتكس_2_مد_مولتي_كولومن_ف_جاوس_2` | `pptx2md.multi_column.f_gauss2` | دالة |
| `بتكس_2_مد_مولتي_كولومن_ف_جاوس_3` | `pptx2md.multi_column.f_gauss3` | دالة |
| `بتكس_2_مد_مولتي_كولومن_فيت_كولومن_موديل` | `pptx2md.multi_column.fit_column_model` | دالة |
| `بتكس_2_مد_مولتي_كولومن_كومبوت_بدف_وفيرلاب` | `pptx2md.multi_column.compute_pdf_overlap` | دالة |
| `بتكس_2_مد_مولتي_كولومن_نورمال_بدف` | `pptx2md.multi_column.normal_pdf` | دالة |
| `بتكس_2_مد_مولتي_كولومن_هل_تو_كولومن_نص` | `pptx2md.multi_column.is_two_column_text` | دالة |
| `بتكس_2_مد_مولتي_كولومن_ونجراوب_شابيس` | `pptx2md.multi_column.ungroup_shapes` | دالة |
| `بتكس_2_مد_وتيلس_بريبار_تيتليس` | `pptx2md.utils.prepare_titles` | دالة |
| `بتكس_2_مد_وتيلس_حمّل_بتكس` | `pptx2md.utils.load_pptx` | دالة |
| `بتكس_2_مد_وتيلس_رجب_إلى_هيكس` | `pptx2md.utils.rgb_to_hex` | دالة |
| `بتكس_2_مد_وتيلس_فيكس_نول_ريلس` | `pptx2md.utils.fix_null_rels` | دالة |
| `بتكس_2_مد_يماج_كونفيرت_ومف_إلى_بنج` | `pptx2md.image.convert_wmf_to_png` | دالة |
| `بتكس_2_مد_ينتري_كونفيرت` | `pptx2md.entry.convert` | دالة |
