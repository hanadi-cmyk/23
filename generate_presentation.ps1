# Generate Professional PPTX Presentation for Al-Jawf Agricultural Platform Prototype Pitch
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

Add-Type -AssemblyName System.Drawing

function To-BGR([int]$r, [int]$g, [int]$b) {
    return [int]($r + ($g * 256) + ($b * 65536))
}

# Color Palette
$COLOR_PRIMARY_DARK = To-BGR 6 78 59       # #064E3B Dark Emerald
$COLOR_PRIMARY      = To-BGR 16 122 75     # #107A4B Green
$COLOR_ACCENT_GOLD  = To-BGR 217 119 6     # #D97706 Amber/Gold
$COLOR_SLATE_DARK   = To-BGR 15 23 42      # #0F172A Deep Slate Navy
$COLOR_BG_LIGHT     = To-BGR 248 250 252   # #F8FAFC Off-white
$COLOR_CARD_BG      = To-BGR 255 255 255   # #FFFFFF Pure White
$COLOR_CARD_BORDER  = To-BGR 226 232 240   # #E2E8F0 Soft Border
$COLOR_TEXT_MAIN    = To-BGR 30 41 59      # #1E293B Charcoal
$COLOR_TEXT_MUTED   = To-BGR 100 116 139   # #64748B Slate Muted
$COLOR_WHITE        = To-BGR 255 255 255   # White
$COLOR_LIGHT_GREEN  = To-BGR 236 253 245   # #ECFDF5 Mint tint
$COLOR_LIGHT_AMBER  = To-BGR 254 243 199   # #FEF3C7 Amber tint
$COLOR_LIGHT_BLUE   = To-BGR 239 246 255   # #EFF6FF Blue tint

$ppt = New-Object -ComObject PowerPoint.Application
$pres = $ppt.Presentations.Add([Microsoft.Office.Core.MsoTriState]::msoFalse)
$pres.PageSetup.SlideWidth = 960
$pres.PageSetup.SlideHeight = 540

$slideCount = 0

function Add-BaseSlide {
    param($title, $category, $notes)
    $script:slideCount++
    $slide = $pres.Slides.Add($script:slideCount, 12) # ppLayoutBlank

    # Slide Background
    $bg = $slide.Shapes.AddShape(1, 0, 0, 960, 540)
    $bg.Fill.Solid()
    $bg.Fill.ForeColor.RGB = $COLOR_BG_LIGHT
    $bg.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse

    # Top Header Accent Bar
    $topBar = $slide.Shapes.AddShape(1, 0, 0, 960, 75)
    $topBar.Fill.Solid()
    $topBar.Fill.ForeColor.RGB = $COLOR_PRIMARY_DARK
    $topBar.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse

    # Top Gold Strip
    $goldBar = $slide.Shapes.AddShape(1, 0, 75, 960, 4)
    $goldBar.Fill.Solid()
    $goldBar.Fill.ForeColor.RGB = $COLOR_ACCENT_GOLD
    $goldBar.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse

    # Header Title
    $txHeader = $slide.Shapes.AddTextbox(1, 40, 12, 880, 55)
    $tf = $txHeader.TextFrame
    $tf.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $tr = $tf.TextRange
    $tr.Text = $title
    $tr.Font.Name = "Arial"
    $tr.Font.Size = 22
    $tr.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $tr.Font.Color.RGB = $COLOR_WHITE
    $tr.ParagraphFormat.Alignment = 3 # ppAlignRight

    # Category Tag on Header Left
    if ($category) {
        $tag = $slide.Shapes.AddShape(5, 50, 20, 220, 34)
        $tag.Fill.Solid()
        $tag.Fill.ForeColor.RGB = $COLOR_PRIMARY
        $tag.Line.ForeColor.RGB = $COLOR_ACCENT_GOLD
        $tag.Line.Weight = 1
        $tfTag = $tag.TextFrame
        $trTag = $tfTag.TextRange
        $trTag.Text = $category
        $trTag.Font.Name = "Arial"
        $trTag.Font.Size = 12
        $trTag.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
        $trTag.Font.Color.RGB = $COLOR_WHITE
        $trTag.ParagraphFormat.Alignment = 2 # ppAlignCenter
    }

    # Bottom Footer
    $footer = $slide.Shapes.AddShape(1, 0, 515, 960, 25)
    $footer.Fill.Solid()
    $footer.Fill.ForeColor.RGB = $COLOR_SLATE_DARK
    $footer.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse

    $txFooter = $slide.Shapes.AddTextbox(1, 40, 517, 880, 20)
    $tfFoot = $txFooter.TextFrame
    $trFoot = $tfFoot.TextRange
    $trFoot.Text = "نموذج أولي لفكرة المشروع - المنصة الإلكترونية الذكية للاستثمار والتسويق الزراعي بمحافظة الجوف"
    $trFoot.Font.Name = "Arial"
    $trFoot.Font.Size = 9
    $trFoot.Font.Color.RGB = To-BGR 203 213 225
    $trFoot.ParagraphFormat.Alignment = 3 # Right

    # Speaker Notes
    if ($notes) {
        try {
            $notesShape = $slide.NotesPage.Shapes.Placeholders.Item(2)
            $notesShape.TextFrame.TextRange.Text = $notes
        } catch {}
    }

    return $slide
}

# ==========================================================
# SLIDE 1: Title Slide (Cover)
# ==========================================================
$slide1 = $pres.Slides.Add(1, 12)
$script:slideCount = 1

# Background Dark Emerald
$bg1 = $slide1.Shapes.AddShape(1, 0, 0, 960, 540)
$bg1.Fill.Solid()
$bg1.Fill.ForeColor.RGB = $COLOR_PRIMARY_DARK
$bg1.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse

# Gold Accent line
$line1 = $slide1.Shapes.AddShape(1, 0, 532, 960, 8)
$line1.Fill.Solid()
$line1.Fill.ForeColor.RGB = $COLOR_ACCENT_GOLD
$line1.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse

# Badge on top
$badge1 = $slide1.Shapes.AddShape(5, 300, 60, 360, 36)
$badge1.Fill.Solid()
$badge1.Fill.ForeColor.RGB = $COLOR_PRIMARY
$badge1.Line.ForeColor.RGB = $COLOR_ACCENT_GOLD
$badge1.Line.Weight = 1.5
$trBadge = $badge1.TextFrame.TextRange
$trBadge.Text = "مسابقة المشاريع الريادية والابتكارية | عرض الفكرة والنموذج الأولي"
$trBadge.Font.Name = "Arial"
$trBadge.Font.Size = 12
$trBadge.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
$trBadge.Font.Color.RGB = $COLOR_WHITE
$trBadge.ParagraphFormat.Alignment = 2

# Main Title Box
$tx1 = $slide1.Shapes.AddTextbox(1, 80, 120, 800, 180)
$tf1 = $tx1.TextFrame
$tf1.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
$tr1 = $tf1.TextRange
$tr1.Text = "منصة الجوف الزراعية الذكية`nمنظومة إلكترونية متكاملة للاستثمار والتسويق الزراعي"
$tr1.Font.Name = "Arial"
$tr1.Font.Size = 34
$tr1.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
$tr1.Font.Color.RGB = $COLOR_WHITE
$tr1.ParagraphFormat.Alignment = 2 # Center

# Subtitle Box
$txSub = $slide1.Shapes.AddTextbox(1, 100, 290, 760, 70)
$tfSub = $txSub.TextFrame
$tfSub.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
$trSub = $tfSub.TextRange
$trSub.Text = "نموذج أولي تصوري (Prototype) يربط المزارعين، التجار، المستثمرين، والناقلين في بيئة رقمية واحدة لتمكين القطاع الزراعي في محافظة الجوف"
$trSub.Font.Name = "Arial"
$trSub.Font.Size = 16
$trSub.Font.Color.RGB = To-BGR 209 250 229 # Light mint
$trSub.ParagraphFormat.Alignment = 2

# Presenter Card
$cardPres = $slide1.Shapes.AddShape(5, 230, 380, 500, 85)
$cardPres.Fill.Solid()
$cardPres.Fill.ForeColor.RGB = $COLOR_SLATE_DARK
$cardPres.Line.ForeColor.RGB = $COLOR_ACCENT_GOLD
$cardPres.Line.Weight = 1
$trPres = $cardPres.TextFrame.TextRange
$trPres.Text = "نوع العرض: نموذج أولي لنيل الموافقة بالبدء بالمشروع`nالهدف: استعراض الفكرة، الأهداف، الأثر المجتمعي، وقابلية التنفيذ`nإعداد وتقديم: فريق عمل المشروع"
$trPres.Font.Name = "Arial"
$trPres.Font.Size = 13
$trPres.Font.Color.RGB = $COLOR_WHITE
$trPres.ParagraphFormat.Alignment = 2

# Slide 1 Notes
try {
    $slide1.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "شريحة الترحيب: مرحباً باللجنة الكريمة والمشرفين. نقدم لكم اليوم فكرة مشروع منصة الجوف الزراعية الذكية كنموذج أولي متكامل يهدف إلى رقمنة القطاع الزراعي في محافظة الجوف وربط كافة أطراف العملية التسويقية والاستثمارية."
} catch {}


# ==========================================================
# SLIDE 2: The Problem (المشكلة التي يسعى لحلها)
# ==========================================================
$slide2 = Add-BaseSlide "المشكلة والواقع الراهن: تحديات القطاع الزراعي في الجوف" "المعيار 1: المشكلة الواقعية" @"
ملاحظات الإلقاء:
- ركز على أن المشكلة حقيقية ومن أرض الواقع وليست افتراضية.
- محافظة الجوف غنية بالإنتاج لكن المزارع يعاني من تسويق محصوله.
- المزارع يضطر للبيع بالخسارة أو يتلف المحصول بسبب احتكار الوسطاء وغياب قنوات البيع المباشرة والناقلين.
"@

# 4 Problem Cards in a Grid
$probs = @(
    @{ Title = "1. تحكم وهيمنة الوسطاء"; Text = "يتحكم السماسرة والوسطاء في أسعار البيع، مما يقلص هامش ربح المزارع ويحرمه من العائد الحقيقي لجهده الموسمي."; Color = $COLOR_LIGHT_AMBER; Border = $COLOR_ACCENT_GOLD },
    @{ Title = "2. تلف المحاصيل وتأخر البيع"; Text = "غياب آليات التواصل السريع والتسويق الرقمي يؤدي لتكدس المحاصيل وتلفها أو بيعها بأسعار زهيدة لإنقاذ ما يمكن إنقاذه."; Color = $COLOR_LIGHT_AMBER; Border = $COLOR_ACCENT_GOLD },
    @{ Title = "3. فجوة الاستثمار وصعوبة الوصول"; Text = "المستثمرون يبحثون عن فرص زراعية واعدة في الجوف، لكن لا يجدون منصة توفر بيانات موثوقة ومباشرة مع أصحاب المزارع."; Color = $COLOR_LIGHT_GREEN; Border = $COLOR_PRIMARY },
    @{ Title = "4. انعدام التنسيق اللوجستي والنقل"; Text = "صعوبة إيجاد وسائل نقل مبردة أو مخصصة في الوقت المناسب لنقل المحاصيل إلى الأسواق الرئيسية ومحافظات الجمهورية."; Color = $COLOR_LIGHT_GREEN; Border = $COLOR_PRIMARY }
)

$positions = @(
    @{ x = 490; y = 100 },
    @{ x = 50;  y = 100 },
    @{ x = 490; y = 295 },
    @{ x = 50;  y = 295 }
)

for ($i = 0; $i -lt 4; $i++) {
    $p = $probs[$i]
    $pos = $positions[$i]
    $card = $slide2.Shapes.AddShape(5, $pos.x, $pos.y, 420, 175)
    $card.Fill.Solid()
    $card.Fill.ForeColor.RGB = $p.Color
    $card.Line.ForeColor.RGB = $p.Border
    $card.Line.Weight = 1.5

    $tx = $slide2.Shapes.AddTextbox(1, $pos.x + 15, $pos.y + 12, 390, 150)
    $tf = $tx.TextFrame
    $tf.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $tr = $tf.TextRange
    $tr.Text = "$($p.Title)`n`n$($p.Text)"
    $tr.Font.Name = "Arial"
    $tr.Font.Size = 13
    $tr.Font.Color.RGB = $COLOR_TEXT_MAIN
    $tr.ParagraphFormat.Alignment = 3 # Right

    # Bold Title line
    $tr.Lines(1).Font.Size = 16
    $tr.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $tr.Lines(1).Font.Color.RGB = $COLOR_PRIMARY_DARK
}


# ==========================================================
# SLIDE 3: The Concept & Solution (فكرة المشروع والحل)
# ==========================================================
$slide3 = Add-BaseSlide "فكرة المشروع: المنصة الإلكترونية الذكية للتسويق والاستثمار" "المعيار 1: فكرة المشروع" @"
ملاحظات الإلقاء:
- وضح جوهر الفكرة: منصة وسيطة تقنية لا تأخذ عمولات خانقة، بل توفر بيئة تواصل وشفافية.
- الفكرة تربط أطراف المنظومة الأربعة لأول مرة في بيئة موحدة متخصصة بمحافظة الجوف.
- المشروع يمثل بوابة الجوف الزراعية للعالم.
"@

# Big Solution Box (Right)
$solBox = $slide3.Shapes.AddShape(5, 50, 100, 860, 130)
$solBox.Fill.Solid()
$solBox.Fill.ForeColor.RGB = $COLOR_LIGHT_GREEN
$solBox.Line.ForeColor.RGB = $COLOR_PRIMARY
$solBox.Line.Weight = 2

$txSol = $slide3.Shapes.AddTextbox(1, 70, 112, 820, 110)
$tfSol = $txSol.TextFrame
$tfSol.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
$trSol = $tfSol.TextRange
$trSol.Text = "ما هو المشروع؟`nمنصة رقمية ذكية صُممت خصيصاً للقطاع الزراعي في محافظة الجوف، تهدف إلى إزالة الوسطاء وربط المزارعين مباشرة بالتجار والمستثمرين وخدمات النقل، عبر واجهات سهلة الاستخدام تدعم عرض المحاصيل، التعاقدات الاستثمارية، والخدمات اللوجستية في منصة موحدة."
$trSol.Font.Name = "Arial"
$trSol.Font.Size = 14
$trSol.Font.Color.RGB = $COLOR_TEXT_MAIN
$trSol.ParagraphFormat.Alignment = 3
$trSol.Lines(1).Font.Size = 18
$trSol.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
$trSol.Lines(1).Font.Color.RGB = $COLOR_PRIMARY_DARK

# 3 Pillars below
$pillars = @(
    @{ Title = "سوق المحاصيل الرقمي"; Desc = "عرض مباشر للمنتجات الزراعية (الكمية، الصنف، السعر، موقع المزرعة بالخريطة) للتجار داخل وخارج الجوف." },
    @{ Title = "نافذة الاستثمار الزراعي"; Desc = "بوابة تعرض أراضي وفرص استثمارية بالمزارع لجذب المستثمرين ورؤوس الأموال للتوسع والإنتاج." },
    @{ Title = "الربط اللوجستي المتكامل"; Desc = "توفير خدمات نقل وتوصيل مرخصة وموثوقة للمحاصيل الزراعية لحمايتها من التلف وضمان وصولها السريع." }
)

for ($i = 0; $i -lt 3; $i++) {
    $pil = $pillars[$i]
    $xPos = 50 + ($i * 295)
    $box = $slide3.Shapes.AddShape(5, $xPos, 250, 275, 230)
    $box.Fill.Solid()
    $box.Fill.ForeColor.RGB = $COLOR_CARD_BG
    $box.Line.ForeColor.RGB = $COLOR_CARD_BORDER
    $box.Line.Weight = 1.5

    # Top indicator stripe
    $strp = $slide3.Shapes.AddShape(1, $xPos, 250, 275, 6)
    $strp.Fill.Solid()
    $strp.Fill.ForeColor.RGB = $COLOR_PRIMARY
    $strp.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse

    $txP = $slide3.Shapes.AddTextbox(1, $xPos + 12, 265, 250, 205)
    $tfP = $txP.TextFrame
    $tfP.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trP = $tfP.TextRange
    $trP.Text = "$($pil.Title)`n`n$($pil.Desc)"
    $trP.Font.Name = "Arial"
    $trP.Font.Size = 13
    $trP.Font.Color.RGB = $COLOR_TEXT_MAIN
    $trP.ParagraphFormat.Alignment = 3
    $trP.Lines(1).Font.Size = 16
    $trP.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trP.Lines(1).Font.Color.RGB = $COLOR_PRIMARY_DARK
}


# ==========================================================
# SLIDE 4: Ecosystem & Beneficiaries (أصحاب المصلحة)
# ==========================================================
$slide4 = Add-BaseSlide "أطراف المنظومة: من يخدم المشروع وما دور كل طرف؟" "نموذج العمل والشركاء" @"
ملاحظات الإلقاء:
- أكد على تكامل الأدوار: المنصة لا تخدم المزارع فقط، بل تبني بيئة متكاملة تهم الجميع.
- كل مستخدم له واجهة وصلاحيات متوافقة مع احتياجه الحقيقي.
- إضافة الناقل تميز المنصة عن أي متجر تقليدي لأن النقل هو عصب الزراعة.
"@

$actors = @(
    @{ Name = "المزارع (المنتج الأساسي)"; Role = "• إضافة وتحديث بيانات المحاصيل والأسعار والكميات.`n• تحديد موقع المزرعة عبر الخريطة.`n• طرح فرص استثمارية بالمزرعة للتمويل والتطوير.`n• استقبال وإدارة طلبات الشراء والتواصل المباشر."; Tint = $COLOR_LIGHT_GREEN },
    @{ Name = "التاجر (المشتري والموزع)"; Role = "• تصفح وفلترة المنتجات الزراعية حسب النوع والسعر.`n• إرسال طلبات الشراء مباشرة للمزارع دون وسيط.`n• التنسيق مع الناقلين المعتمدين لشحن البضاعة.`n• الاستفادة من التوريد المنتظم والموثوق."; Tint = $COLOR_LIGHT_AMBER },
    @{ Name = "المستثمر (شريك التنمية)"; Role = "• البحث عن فرص استثمارية زراعية واعدة في الجوف.`n• الاطلاع على دراسات الجدوى ورأس المال المطلوب.`n• تقديم عروض استثمارية والشراكة مع المزارعين.`n• متابعة مراحل وتقدم المشاريع الاستثمارية."; Tint = $COLOR_LIGHT_BLUE },
    @{ Name = "الناقل (شريان الإمداد)"; Role = "• تسجيل مركبات النقل وتحديد السعات المتاحة.`n• تحديد مناطق التغطية ونوع النقل (مبرد / عادي).`n• استقبال طلبات النقل من المزارعين والتجار.`n• ضمان سلامة وسرعة توريد المحاصيل للأسواق."; Tint = To-BGR 243 232 255 }
)

for ($i = 0; $i -lt 4; $i++) {
    $act = $actors[$i]
    $xPos = 50 + ($i * 220)
    $c = $slide4.Shapes.AddShape(5, $xPos, 110, 205, 375)
    $c.Fill.Solid()
    $c.Fill.ForeColor.RGB = $act.Tint
    $c.Line.ForeColor.RGB = $COLOR_CARD_BORDER
    $c.Line.Weight = 1.5

    $txA = $slide4.Shapes.AddTextbox(1, $xPos + 10, 120, 185, 355)
    $tfA = $txA.TextFrame
    $tfA.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trA = $tfA.TextRange
    $trA.Text = "$($act.Name)`n`n$($act.Role)"
    $trA.Font.Name = "Arial"
    $trA.Font.Size = 12
    $trA.Font.Color.RGB = $COLOR_TEXT_MAIN
    $trA.ParagraphFormat.Alignment = 3
    $trA.Lines(1).Font.Size = 14
    $trA.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trA.Lines(1).Font.Color.RGB = $COLOR_PRIMARY_DARK
}


# ==========================================================
# SLIDE 5: Project Objectives (أهداف المشروع والفائدة)
# ==========================================================
$slide5 = Add-BaseSlide "أهداف المشروع: ما الذي سيقدمه وما الفائدة منه؟" "المعيار 3: أهداف المشروع" @"
ملاحظات الإلقاء:
- وضح للمحكمين أن الأهداف واقعية ومقاسة.
- الانتقال من البيع الاضطراري إلى التسويق الذكي.
- دعم التحول الرقمي للقطاع الزراعي في اليمن ابتداءً من سلة غذاء البلاد (الجوف).
"@

$goals = @(
    @{ Num = "01"; Title = "تمكين المزارع ورفع هامش ربحه"; Desc = "القضاء على الاستغلال والتسعير العشوائي، وتمكين المزارع من عرض محصوله بالسعر العادل للمشترين مباشرة." },
    @{ Num = "02"; Title = "تقليل الفاقد والهدر الزراعي"; Desc = "تسريع وتيرة التعاقد والبيع المسبق قبل الحصاد، وتأمين النقل الفوري لحماية المحاصيل الحساسة من التلف." },
    @{ Num = "03"; Title = "جذب الاستثمارات الزراعية للجوف"; Desc = "تسليط الضوء على خصوبة أراضي المحافظة وطرح فرص استثمارية حقيقية تشجع رجال الأعمال على الاستثمار." },
    @{ Num = "04"; Title = "بناء قاعدة بيانات زراعية رقمية"; Desc = "توثيق حجم الإنتاج، أنواع المحاصيل، والمواسم في الجوف، مما يوفر مؤشرات اقتصادية دقيقة لمتخذي القرار." }
)

for ($i = 0; $i -lt 4; $i++) {
    $g = $goals[$i]
    $yPos = 100 + ($i * 95)
    $box = $slide5.Shapes.AddShape(5, 50, $yPos, 860, 82)
    $box.Fill.Solid()
    $box.Fill.ForeColor.RGB = $COLOR_CARD_BG
    $box.Line.ForeColor.RGB = $COLOR_CARD_BORDER
    $box.Line.Weight = 1.5

    # Number Badge on right
    $nb = $slide5.Shapes.AddShape(5, 830, $yPos + 16, 65, 50)
    $nb.Fill.Solid()
    $nb.Fill.ForeColor.RGB = $COLOR_PRIMARY
    $nb.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse
    $trNb = $nb.TextFrame.TextRange
    $trNb.Text = $g.Num
    $trNb.Font.Name = "Arial"
    $trNb.Font.Size = 20
    $trNb.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trNb.Font.Color.RGB = $COLOR_WHITE
    $trNb.ParagraphFormat.Alignment = 2

    # Text
    $txG = $slide5.Shapes.AddTextbox(1, 70, $yPos + 10, 740, 65)
    $tfG = $txG.TextFrame
    $tfG.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trG = $tfG.TextRange
    $trG.Text = "$($g.Title)`n$($g.Desc)"
    $trG.Font.Name = "Arial"
    $trG.Font.Size = 12
    $trG.Font.Color.RGB = $COLOR_TEXT_MUTED
    $trG.ParagraphFormat.Alignment = 3
    $trG.Lines(1).Font.Size = 15
    $trG.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trG.Lines(1).Font.Color.RGB = $COLOR_PRIMARY_DARK
}


# ==========================================================
# SLIDE 6: Social & Economic Impact (الأثر المجتمعي)
# ==========================================================
$slide6 = Add-BaseSlide "الأثر المجتمعي والاقتصادي: كيف يخدم المشروع المجتمع؟" "المعيار 4: الأثر المجتمعي" @"
ملاحظات الإلقاء:
- المسابقات تولي اهتماماً كبيراً لـ Social Impact (الأثر المجتمعي).
- الجوف تعتمد بشكل رئيسي على الزراعة، فأي تحسين في هذا القطاع يمس حياة آلاف الأسر مباشرة.
- المشروع يساهم في الأمن الغذائي الوطني ويخلق وظائف جديدة للشباب.
"@

$impacts = @(
    @{ Area = "تحسين المستوى المعيشي للمزارعين"; Details = "دعم آلاف الأسر الريفية التي تعتمد كلياً على الزراعة، من خلال ضمان عائد مادي عادل يحميهم من الديون وخسائر المواسم المتعاقبة."; Color = $COLOR_LIGHT_GREEN; Border = $COLOR_PRIMARY },
    @{ Area = "دعم الأمن الغذائي والاكتفاء الذاتي"; Details = "تسهيل تدفق منتجات الجوف (قمح، فواكه، خضروات) إلى كافة الأسواق والمحافظات اليمنية، مما يعزز سلاسل الإمداد الغذائي الوطني."; Color = $COLOR_LIGHT_AMBER; Border = $COLOR_ACCENT_GOLD },
    @{ Area = "خلق فرص عمل جديدة للشباب"; Details = "توليد وظائف مستحدثة في خدمات النقل والتوزيع، والتسويق الرقمي الزراعي، وتوثيق المزارع، وإدارة المحتوى والعمليات."; Color = $COLOR_LIGHT_BLUE; Border = To-BGR 37 99 235 },
    @{ Area = "حماية البيئة وتقليل الهدر الغذائي"; Details = "تقليص الفاقد من المحاصيل عبر الربط المباشر مع الناقلين، وحفظ الموارد الطبيعية والمائية المهدرة في محاصيل كانت تتلف قبل بيعها."; Color = $COLOR_LIGHT_GREEN; Border = $COLOR_PRIMARY }
)

for ($i = 0; $i -lt 4; $i++) {
    $imp = $impacts[$i]
    $pos = $positions[$i]
    $card = $slide6.Shapes.AddShape(5, $pos.x, $pos.y, 420, 175)
    $card.Fill.Solid()
    $card.Fill.ForeColor.RGB = $imp.Color
    $card.Line.ForeColor.RGB = $imp.Border
    $card.Line.Weight = 1.5

    $tx = $slide6.Shapes.AddTextbox(1, $pos.x + 15, $pos.y + 15, 390, 145)
    $tf = $tx.TextFrame
    $tf.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $tr = $tf.TextRange
    $tr.Text = "$($imp.Area)`n`n$($imp.Details)"
    $tr.Font.Name = "Arial"
    $tr.Font.Size = 13
    $tr.Font.Color.RGB = $COLOR_TEXT_MAIN
    $tr.ParagraphFormat.Alignment = 3
    $tr.Lines(1).Font.Size = 16
    $tr.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $tr.Lines(1).Font.Color.RGB = $COLOR_PRIMARY_DARK
}


# ==========================================================
# SLIDE 7: Key Features & Innovation (مميزات المشروع التنافسية)
# ==========================================================
$slide7 = Add-BaseSlide "مميزات المشروع: ما الذي يميّز المنصة عن غيرها؟" "المعيار 5: المميزات التنافسية" @"
ملاحظات الإلقاء:
- المقارنة: ليست مجرد مجموعة واتساب أو متجر إلكتروني عام.
- ميزات فريدة: توثيق رسمي، تحديد مواقع المزارع بخرائط، ومحادثات مدمجة.
- تصميم مخصص لطبيعة وثقافة المزارع اليمني (بساطة وسهولة مطلقة).
"@

$feats = @(
    @{ Title = "1. شمولية الأطراف في منصة واحدة"; Desc = "المنصة الوحيدة التي تجمع المزارع والتاجر والمستثمر مع الناقل اللوجستي في دورة عمل متكاملة لا تنقصها أي حلقة." },
    @{ Title = "2. التوثيق والمصداقية العالية"; Desc = "نظام توثيق رقمي للحسابات والمزارع تحت إشراف المنصة، مما يقضي على العروض الوهمية والاحتيال ويضمن الجدية." },
    @{ Title = "3. الخرائط والتحديد الجغرافي (GIS)"; Desc = "تحديد موقع المزرعة على الخريطة بدقة، لتسهيل معاينة المحصول، وحساب مسافة وتكلفة النقل اللوجستي آلياً." },
    @{ Title = "4. سهولة الاستخدام وتناسب الفئات"; Desc = "واجهات عربية مبسطة للغاية صُممت خصيصاً لتناسب ثقافة المزارع العادي وتعمل بكفاءة على أبسط الهواتف الذكية." }
)

for ($i = 0; $i -lt 4; $i++) {
    $f = $feats[$i]
    $pos = $positions[$i]
    $card = $slide7.Shapes.AddShape(5, $pos.x, $pos.y, 420, 175)
    $card.Fill.Solid()
    $card.Fill.ForeColor.RGB = $COLOR_CARD_BG
    $card.Line.ForeColor.RGB = $COLOR_CARD_BORDER
    $card.Line.Weight = 1.5

    # Tag on top
    $tbar = $slide7.Shapes.AddShape(1, $pos.x, $pos.y, 420, 5)
    $tbar.Fill.Solid()
    $tbar.Fill.ForeColor.RGB = $COLOR_ACCENT_GOLD
    $tbar.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse

    $tx = $slide7.Shapes.AddTextbox(1, $pos.x + 15, $pos.y + 15, 390, 145)
    $tf = $tx.TextFrame
    $tf.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $tr = $tf.TextRange
    $tr.Text = "$($f.Title)`n`n$($f.Desc)"
    $tr.Font.Name = "Arial"
    $tr.Font.Size = 13
    $tr.Font.Color.RGB = $COLOR_TEXT_MAIN
    $tr.ParagraphFormat.Alignment = 3
    $tr.Lines(1).Font.Size = 16
    $tr.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $tr.Lines(1).Font.Color.RGB = $COLOR_PRIMARY_DARK
}


# ==========================================================
# SLIDE 8: Visual Prototype & User Journey (النموذج الأولي)
# ==========================================================
$slide8 = Add-BaseSlide "النموذج الأولي (Prototype): رحلة المستخدم وتدفق العمليات" "المعيار 6: النموذج الأولي" @"
ملاحظات الإلقاء:
- هذا هو النموذج الأولي المطلوب للمسابقة: تصور متكامل لرحلة المستخدم.
- العملية تبدأ من نشر المحصول وتنتهي بالتسليم وتحديث الحالة بسلاسة وأمان.
- المنصة لا تتدخل في التحصيل المالي لتفادي التعقيدات البنكية، بل تركز على الربط والتنسيق المباشر.
"@

# 4 Steps Horizontal Flow
$steps = @(
    @{ Step = "الخطوة 1"; Title = "التسجيل والتوثيق"; Desc = "المستخدم (مزارع/تاجر/مستثمر/ناقل) ينشئ حسابه ويوثق هويته ومزرعته." },
    @{ Step = "الخطوة 2"; Title = "العرض والطلب"; Desc = "المزارع يعرض محصوله أو فرصته، والتاجر يتصفح ويفلتر المنتجات بسهولة." },
    @{ Step = "الخطوة 3"; Title = "التنسيق والاتفاق"; Desc = "إنشاء طلب الشراء أو الاستثمار والتواصل المباشر والاتفاق على الشروط." },
    @{ Step = "الخطوة 4"; Title = "النقل والتنفيذ"; Desc = "طلب خدمات الناقل المناسب لنقل البضاعة وتحديث حالة التسليم في المنصة." }
)

for ($i = 0; $i -lt 4; $i++) {
    $s = $steps[$i]
    $xPos = 50 + ($i * 220)
    $card = $slide8.Shapes.AddShape(5, $xPos, 120, 205, 340)
    $card.Fill.Solid()
    $card.Fill.ForeColor.RGB = $COLOR_CARD_BG
    $card.Line.ForeColor.RGB = $COLOR_PRIMARY
    $card.Line.Weight = 1.5

    # Step Badge
    $sBadge = $slide8.Shapes.AddShape(5, $xPos + 35, 135, 135, 35)
    $sBadge.Fill.Solid()
    $sBadge.Fill.ForeColor.RGB = $COLOR_PRIMARY_DARK
    $sBadge.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse
    $trSb = $sBadge.TextFrame.TextRange
    $trSb.Text = $s.Step
    $trSb.Font.Name = "Arial"
    $trSb.Font.Size = 13
    $trSb.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trSb.Font.Color.RGB = $COLOR_WHITE
    $trSb.ParagraphFormat.Alignment = 2

    $txS = $slide8.Shapes.AddTextbox(1, $xPos + 10, 185, 185, 260)
    $tfS = $txS.TextFrame
    $tfS.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trS = $tfS.TextRange
    $trS.Text = "$($s.Title)`n`n$($s.Desc)"
    $trS.Font.Name = "Arial"
    $trS.Font.Size = 13
    $trS.Font.Color.RGB = $COLOR_TEXT_MAIN
    $trS.ParagraphFormat.Alignment = 2
    $trS.Lines(1).Font.Size = 16
    $trS.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trS.Lines(1).Font.Color.RGB = $COLOR_PRIMARY_DARK
}


# ==========================================================
# SLIDE 9: Prototype Screens Overview (واجهات المنصة المنجزة)
# ==========================================================
$slide9 = Add-BaseSlide "واجهات النموذج الأولي: جاهزية التصور البصري للنظام" "استعراض الشاشات (UI/UX)" @"
ملاحظات الإلقاء:
- تم إعداد وتصميم النموذج الأولي كاملاً (أكثر من 55 واجهة وشاشة تفاعلية).
- التصميم جاهز بصرياً ويشمل حالات النجاح والخطأ وحالات عدم الاتصال (Offline).
- يوضح للمحكمين أن الفريق قطع شوطاً كبيراً جداً في التحليل والتصميم وليس مجرد فكرة نظرية.
"@

# 4 Key Screens summary cards
$screens = @(
    @{ Name = "1. سوق المحاصيل والمنتجات"; Desc = "• شبكة عروض المنتجات مع صور المحصول والسعر والكمية.`n• فلاتر سريعة حسب نوع المحصول (فواكه، حبوب، خضار).`n• زر مباشر لطلب الشراء والتواصل الفوري مع المزارع." },
    @{ Name = "2. لوحة تحكم المزارع"; Desc = "• نموذج إضافة محصول مع تحديد الإحداثيات الجغرافية.`n• إدارة الطلبات الواردة وتغيير حالتها (قبول/رفض/مكتمل).`n• نافذة طرح الفرص الاستثمارية الزراعية بالمزرعة." },
    @{ Name = "3. بوابة الفرص الاستثمارية"; Desc = "• استعراض الأراضي والمشاريع الزراعية الجاهزة للشراكة.`n• تفاصيل رأس المال المطلوب والمساحة والمحصول المستهدف.`n• إرسال عروض الاستثمار والتواصل مع صاحب الأرض." },
    @{ Name = "4. شبكة النقل واللوجستيات"; Desc = "• دليل الناقلين المعتمدين وسعة الشاحنات وأنواعها.`n• تحديد مناطق الانطلاق والوصول والتكلفة التقريبية.`n• طلب خدمة النقل المباشر للمحاصيل الحساسة." }
)

for ($i = 0; $i -lt 4; $i++) {
    $sc = $screens[$i]
    $pos = $positions[$i]
    $card = $slide9.Shapes.AddShape(5, $pos.x, $pos.y, 420, 175)
    $card.Fill.Solid()
    $card.Fill.ForeColor.RGB = $COLOR_CARD_BG
    $card.Line.ForeColor.RGB = $COLOR_PRIMARY
    $card.Line.Weight = 1.5

    $tx = $slide9.Shapes.AddTextbox(1, $pos.x + 15, $pos.y + 12, 390, 150)
    $tf = $tx.TextFrame
    $tf.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $tr = $tf.TextRange
    $tr.Text = "$($sc.Name)`n`n$($sc.Desc)"
    $tr.Font.Name = "Arial"
    $tr.Font.Size = 12
    $tr.Font.Color.RGB = $COLOR_TEXT_MAIN
    $tr.ParagraphFormat.Alignment = 3
    $tr.Lines(1).Font.Size = 15
    $tr.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $tr.Lines(1).Font.Color.RGB = $COLOR_PRIMARY_DARK
}


# ==========================================================
# SLIDE 10: Feasibility & Readiness (قابلية التنفيذ والجدوى)
# ==========================================================
$slide10 = Add-BaseSlide "قابلية التنفيذ: هل الفكرة قابلة للتطبيق على أرض الواقع؟" "المعيار 2: قابلية التنفيذ" @"
ملاحظات الإلقاء:
- معيار حاسم جداً للجنة: هل يمكن تنفيذ هذا المشروع أم هو خيالي؟
- الإجابة: نعم 100%، فالتقنيات متوفرة وشائعة ولا تحتاج أجهزة خاصة.
- الدراسة الميدانية تمت مسبقاً وتأكدنا من حاجة المزارعين ومكتب الزراعة بالجوف.
- وثائق هندسة البرمجيات والتحليل (SRS) مكتملة وموثقة بدقة.
"@

$feas = @(
    @{ Title = "1. الجدوى التقنية (Technical Feasibility)"; Points = "• تعتمد المنصة على أحدث أطر العمل القياسية السحابية المتوفرة عالمياً ومحلياً.`n• لا تتطلب أجهزة معقدة من المزارعين، بل تعمل عبر متصفحات الهواتف الذكية العادية.`n• إمكانية العمل في ظروف الاتصال الضعيف بالإنترنت (Offline-friendly)." },
    @{ Title = "2. الجدوى التشغيلية والميدانية (Operational)"; Points = "• تم التحقق من الحاجة الماسة عبر مقابلات مع مزارعي الجوف ومكتب الزراعة بالمحافظة.`n• إقبال كبير وترحيب من المزارعين للحصول على قناة تواصل مباشرة مع تجار المدن الكبرى.`n• بساطة العمليات الإدارية التي تديرها المنصة دون تعقيدات بنكية أو جمركية." },
    @{ Title = "3. الجاهزية والتوثيق الهندسي (Readiness)"; Points = "• تم إنجاز وثيقة المتطلبات الوظيفية وهندسة البرمجيات بالكامل (SRS).`n• تم بناء مخططات حالات الاستخدام ومخطط العلاقات لقواعد البيانات (ERD).`n• توفر نموذج أولي تفاعلي للواجهات جاهز للتطوير فور نيل الموافقة." }
)

for ($i = 0; $i -lt 3; $i++) {
    $f = $feas[$i]
    $yPos = 100 + ($i * 125)
    $box = $slide10.Shapes.AddShape(5, 50, $yPos, 860, 115)
    $box.Fill.Solid()
    $box.Fill.ForeColor.RGB = $COLOR_CARD_BG
    $box.Line.ForeColor.RGB = $COLOR_CARD_BORDER
    $box.Line.Weight = 1.5

    # Side stripe
    $st = $slide10.Shapes.AddShape(1, 895, $yPos, 15, 115)
    $st.Fill.Solid()
    $st.Fill.ForeColor.RGB = $COLOR_PRIMARY
    $st.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse

    $txF = $slide10.Shapes.AddTextbox(1, 65, $yPos + 10, 815, 95)
    $tfF = $txF.TextFrame
    $tfF.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trF = $tfF.TextRange
    $trF.Text = "$($f.Title)`n$($f.Points)"
    $trF.Font.Name = "Arial"
    $trF.Font.Size = 12
    $trF.Font.Color.RGB = $COLOR_TEXT_MAIN
    $trF.ParagraphFormat.Alignment = 3
    $trF.Lines(1).Font.Size = 15
    $trF.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trF.Lines(1).Font.Color.RGB = $COLOR_PRIMARY_DARK
}


# ==========================================================
# SLIDE 11: Roadmap & Next Steps (خطة الانتقال للتنفيذ)
# ==========================================================
$slide11 = Add-BaseSlide "خطة العمل وخارطة الطريق: مراحل المشروع عند نيل الموافقة" "خارطة الطريق (Roadmap)" @"
ملاحظات الإلقاء:
- وضح للمحكمين أن خطة التنفيذ مدروسة ومرحلية بعد اعتماد النموذج الأولي.
- لا نقفز قفزات عشوائية بل نبدأ بنسخة MVP تجريبية في مناطق محددة بالجوف.
- نيل الموافقة اليوم هو شارة الانطلاق لتطبيق هذه الخطة الزمنية الواضحة.
"@

$phases = @(
    @{ Phase = "المرحلة الأولى"; Time = "الشهر 1 - 2"; Title = "اعتماد الفكرة والتصميم النهائي"; Desc = "• نيل موافقة المسابقة واعتماد النموذج الأولي.`n• مواءمة الواجهات التفصيلية (UI/UX).`n• تجهيز بيئة التطوير وقواعد البيانات." },
    @{ Phase = "المرحلة الثانية"; Time = "الشهر 3 - 4"; Title = "تطوير النسخة التجريبية (MVP)"; Desc = "• بناء البوابة البرمجية الأساسية للمزارع والتاجر.`n• تفعيل محرك البحث الجغرافي وسوق العروض.`n• اختبار الوظائف الأساسية وتأمين البيانات." },
    @{ Phase = "المرحلة الثالثة"; Time = "الشهر 5"; Title = "الإطلاق التجريبي الميداني"; Desc = "• تجربة المنصة مع عينة مختارة من مزارعي الجوف.`n• تسجيل وتوثيق أوائل التجار والناقلين.`n• قياس التغذية الراجعة وتحسين تجربة الاستخدام." },
    @{ Phase = "المرحلة الرابعة"; Time = "الشهر 6 وما بعده"; Title = "الإطلاق الرسمي والتوسع"; Desc = "• التدشين الرسمي للمنصة على مستوى محافظة الجوف.`n• فتح باب الفرص الاستثمارية الكبرى.`n• التوسع التدريجي لتغطية محافظات إضافية." }
)

for ($i = 0; $i -lt 4; $i++) {
    $ph = $phases[$i]
    $xPos = 50 + ($i * 220)
    $card = $slide11.Shapes.AddShape(5, $xPos, 110, 205, 375)
    $card.Fill.Solid()
    $card.Fill.ForeColor.RGB = $COLOR_CARD_BG
    $card.Line.ForeColor.RGB = $COLOR_PRIMARY
    $card.Line.Weight = 1.5

    # Phase Header
    $phHeader = $slide11.Shapes.AddShape(5, $xPos, 110, 205, 55)
    $phHeader.Fill.Solid()
    $phHeader.Fill.ForeColor.RGB = $COLOR_PRIMARY_DARK
    $phHeader.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse
    $trPhH = $phHeader.TextFrame.TextRange
    $trPhH.Text = "$($ph.Phase)`n$($ph.Time)"
    $trPhH.Font.Name = "Arial"
    $trPhH.Font.Size = 12
    $trPhH.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trPhH.Font.Color.RGB = $COLOR_WHITE
    $trPhH.ParagraphFormat.Alignment = 2

    $txPh = $slide11.Shapes.AddTextbox(1, $xPos + 8, 175, 189, 300)
    $tfPh = $txPh.TextFrame
    $tfPh.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trPh = $tfPh.TextRange
    $trPh.Text = "$($ph.Title)`n`n$($ph.Desc)"
    $trPh.Font.Name = "Arial"
    $trPh.Font.Size = 12
    $trPh.Font.Color.RGB = $COLOR_TEXT_MAIN
    $trPh.ParagraphFormat.Alignment = 3
    $trPh.Lines(1).Font.Size = 14
    $trPh.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $trPh.Lines(1).Font.Color.RGB = $COLOR_PRIMARY_DARK
}


# ==========================================================
# SLIDE 12: Conclusion & Call to Action (الختام والموافقة)
# ==========================================================
$slide12 = $pres.Slides.Add(12, 12)

$bg12 = $slide12.Shapes.AddShape(1, 0, 0, 960, 540)
$bg12.Fill.Solid()
$bg12.Fill.ForeColor.RGB = $COLOR_PRIMARY_DARK
$bg12.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse

# Top gold strip
$gTop = $slide12.Shapes.AddShape(1, 0, 0, 960, 6)
$gTop.Fill.Solid()
$gTop.Fill.ForeColor.RGB = $COLOR_ACCENT_GOLD
$gTop.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse

# Main Pitch Box
$pitchBox = $slide12.Shapes.AddShape(5, 100, 70, 760, 240)
$pitchBox.Fill.Solid()
$pitchBox.Fill.ForeColor.RGB = $COLOR_SLATE_DARK
$pitchBox.Line.ForeColor.RGB = $COLOR_ACCENT_GOLD
$pitchBox.Line.Weight = 2

$txPitch = $slide12.Shapes.AddTextbox(1, 120, 85, 720, 210)
$tfPitch = $txPitch.TextFrame
$tfPitch.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
$trPitch = $tfPitch.TextRange
$trPitch.Text = "لماذا يستحق هذا المشروع موافقتكم واعتماده؟`n`n• مشكلة واقعية ملحة: مزارعو الجوف ينتجون بجودة عالية لكنهم يفقدون جهدهم بسبب أزمة التسويق والنقل.`n• حل تقني متكامل وقابل للتطبيق: نموذج أولي واضح يربط 4 فئات حيوية ولا يتطلب بنية تحتية مستحيلة.`n• أثر تنموي مضاعف: يدعم المزارع، ينشط الاستثمار، يحمي الأمن الغذائي، ويخلق فرص عمل واعدة.`n• جاهزية تامة للانطلاق: فريق العمل أنجز التحليل الهندسي الكامل ومستعد للبدء فوراً."
$trPitch.Font.Name = "Arial"
$trPitch.Font.Size = 13
$trPitch.Font.Color.RGB = $COLOR_WHITE
$trPitch.ParagraphFormat.Alignment = 3
$trPitch.Lines(1).Font.Size = 18
$trPitch.Lines(1).Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
$trPitch.Lines(1).Font.Color.RGB = $COLOR_ACCENT_GOLD

# Call to Action / Approval Request
$ctaBox = $slide12.Shapes.AddShape(5, 180, 330, 600, 75)
$ctaBox.Fill.Solid()
$ctaBox.Fill.ForeColor.RGB = $COLOR_PRIMARY
$ctaBox.Line.ForeColor.RGB = $COLOR_WHITE
$ctaBox.Line.Weight = 1.5

$trCta = $ctaBox.TextFrame.TextRange
$trCta.Text = "نطلب بكل ثقة موافقتكم الكريمة على اعتماد فكرة المشروع والبدء في التنفيذ`nشكراً لحسن استماعكم، ونسعد باستقبال ملاحظاتكم وأسئلتكم القيمة"
$trCta.Font.Name = "Arial"
$trCta.Font.Size = 14
$trCta.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
$trCta.Font.Color.RGB = $COLOR_WHITE
$trCta.ParagraphFormat.Alignment = 2

# Slide 12 Notes
try {
    $slide12.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "خاتمة العرض: نختم عرضنا بتأكيد أن فكرة المنصة ليست مجرد ترف تقني بل حاجة تنموية ملحة لمحافظة الجوف. مشروعنا جاهز، خطتنا واضحة، ونأمل نيل موافقتكم الكريمة لنبدأ خطوات التنفيذ على أرض الواقع. شكراً لكم ويسعدنا الإجابة عن كل أسئلتكم."
} catch {}


# ==========================================================
# SAVE PRESENTATION
# ==========================================================
$outputPath = Join-Path (Get-Location) "عرض_نموذج_أولي_المنصة_الزراعية_الجوف.pptx"
$pres.SaveAs($outputPath)
$pres.Close()
$ppt.Quit()

Write-Host "SUCCESS: Generated presentation with $($script:slideCount) slides at: $outputPath"
