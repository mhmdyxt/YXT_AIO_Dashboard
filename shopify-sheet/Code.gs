/**
 * YXT Dashboard - متاجر Shopify → Google Sheets (النسخة 3: كله بالعربي)
 *
 * التركيب: Extensions > Apps Script → امسح الكود القديم والصق الملف ده كله → Save.
 * بعدها ارجع للشيت واعمل Refresh، ومن قائمة "Shopify" اختار "1) تجهيز / ترقية الشيت".
 * الترقية آمنة: مش بتمسح بيانات المتاجر ولا الـ Secrets، وبتغيّر أسماء الشيتات الإنجليزي للعربي.
 *
 * كل شيت فوقه (أو جنبه) شرح بسيط: بيعرض إيه، وتستفيد منه إزاي. ونفس الشرح موجود في شيت "الدليل".
 */

// ---------------- أسماء الشيتات ----------------
var SH = {
  settings: 'الإعدادات',
  dash: 'الملخص',
  daily: 'المبيعات اليومية',
  orders: 'الطلبات',
  campaigns: 'الحملات',
  sources: 'المصادر',
  times: 'أوقات الشراء',
  whatsapp: 'حملات الواتساب',
  queries: 'التقارير',
  guide: 'الدليل'
};
// أسماء النسخ القديمة → الأسماء الجديدة
var OLD_NAMES = { 'Settings': SH.settings, 'Dashboard': SH.dash, 'Daily': SH.daily, 'Orders': SH.orders, 'Queries': SH.queries };
var OLD_REPORT_NAMES = ['Sales_Daily', 'Traffic_Sources', 'Sales_Monthly', 'Sales_Weekly', 'Traffic_By_Source', 'Source_By_Device',
  'ChatGPT_Daily', 'AI_Channels', 'Campaign_Funnel', 'Landing_Pages', 'Funnel_Daily', 'Sessions_Daily', 'Top_Products',
  'Sessions_By_Country', 'Orders_Attribution'];

var HDR = 5;                 // صف عناوين الجدول في شيتات البيانات (الصفوف 1-3 للشرح)
var MAX_STORES = 5;
var STORE_FIRST_ROW = 2;
var G_ROW = 9;               // أول صف للإعدادات العامة في شيت جديد
var HEADER_BG = '#2d1b3d';      // بنفسجي غامق
var HEADER_FG = '#ffffff';
var ACCENT = '#c9a227';         // دهبي
var BAND_1 = '#ffffff', BAND_2 = '#f6f3f9';
var DOC_BG = '#fff6d6';
var TOTAL_BG = '#efe7d0';
var YES = 'نعم', NO = 'لا', UNKNOWN = 'غير معروف';
var PCT_FMT = '0.0%';
var CHANGE_FMT = '[Color10]+0%;[Red]-0%;0%';
var MONEY_FMT = '#,##0.000';
var REPORT_PLACEHOLDER = '{الفترة}';

var CH = {
  search: 'بحث جوجل (مجاني)', paid: 'إعلانات مدفوعة', social: 'سوشيال ميديا', ai: 'ذكاء اصطناعي (ChatGPT)',
  wa: 'واتساب / رسائل', email: 'إيميل', direct: 'مباشر', utm: 'حملات UTM تانية', other: 'مواقع تانية', unknown: UNKNOWN
};
var CHANNELS = [CH.paid, CH.social, CH.ai, CH.search, CH.wa, CH.email, CH.direct, CH.utm, CH.other, CH.unknown];
var WEEKDAYS = ['الاتنين', 'التلات', 'الأربع', 'الخميس', 'الجمعة', 'السبت', 'الحد']; // ترتيب Utilities 'u' = 1..7
var WEEK_ORDER = ['السبت', 'الحد', 'الاتنين', 'التلات', 'الأربع', 'الخميس', 'الجمعة'];

// ======================================================================
// الشرح: [العنوان، بيعرض إيه، تستفيد منه إزاي]
// ======================================================================
var SHEET_DOCS = {};
SHEET_DOCS[SH.settings] = ['الإعدادات',
  'هنا بتكتب بيانات متاجرك (صف لكل متجر)، والفترة اللي عايز تشوف أرقامها.',
  'عايز تشوف شهر نوفمبر بس؟ اكتب في «من تاريخ» 2026-11-01 وفي «إلى تاريخ» 2026-11-30، وبعدين من قائمة Shopify اختار «تحديث كل البيانات». لو سبتهم فاضيين هيجيب آخر كام يوم (الرقم اللي في «عدد أيام الطلبات»). عايز متجر واحد بس؟ شيل العلامة من «مفعّل؟» قدام الباقيين.'];
SHEET_DOCS[SH.dash] = ['الملخص: أهم الأرقام في صفحة واحدة',
  'كل متجر باع بكام وكام طلب، ومقارنة بالفترة اللي قبلها بنفس الطول، والزباين جايين منين، ورسم للمبيعات كل يوم.',
  'ابدأ يومك من هنا. لو «التغيير» أحمر وبالسالب (مثلاً -30%) يبقى المبيعات قلت عن الفترة اللي قبلها: روح لشيت «الحملات» وشوف أنهي حملة وقفت أو ضعفت. لو «% زباين جداد» عالي جداً وقليل اللي بيرجعوا، ابدأ تبعت عروض للي اشتروا قبل كده.'];
SHEET_DOCS[SH.daily] = ['المبيعات اليومية',
  'كل يوم في سطر، وكل متجر في عمود، وفيه مبيعات اليوم ده بالعملة الموحدة (من غير الطلبات الملغية).',
  'شوف أنهي أيام المبيعات طلعت أو نزلت فيها، وافتكر عملت إيه اليوم ده (نزّلت إعلان؟ عرض؟ بعت رسايل؟). الرسم اللي في «الملخص» جاي من هنا.'];
SHEET_DOCS[SH.orders] = ['الطلبات: كل طلب لوحده',
  'كل طلب من كل المتاجر في الفترة: المبلغ، والزبون جديد ولا قديم، وجه منين (أول زيارة وآخر زيارة قبل ما يشتري).',
  'ده المخزن اللي كل الحسابات طالعة منه. اعمل Data > Create a filter وفلتر زي ما تحب. مثلاً اختار «ذكاء اصطناعي (ChatGPT)» في عمود «المصدر (آخر زيارة)» تشوف كل طلبات ChatGPT اشتروا إيه وبكام. متكتبش فيه بإيدك، بيتمسح ويتكتب من جديد مع كل تحديث.'];
SHEET_DOCS[SH.campaigns] = ['الحملات: كل حملة جابت كام',
  'كل حملة إعلانية (اسمها من الـ UTM اللي في اللينك) جابت كام طلب وكام فلوس. «آخر لمسة» = الحملة اللي الزبون جه منها وهو بيشتري. «أول لمسة» = الحملة اللي عرّفته بيك أول مرة. «بدون حملة» = طلبات لينكها مكانش فيه UTM.',
  'قارن الفلوس اللي الحملة جابتها بالفلوس اللي صرفتها عليها: حملة جايبة 500 دينار وانت صارف عليها 600 يبقى خسرانة، وقفها أو غيّرها. لو حملة «أول لمسة» فيها كبيرة و«آخر لمسة» صغيرة، يبقى هي اللي بتعرّف الناس بيك حتى لو مش هي اللي بتقفل البيعة، فماتقفلهاش بسرعة.'];
SHEET_DOCS[SH.sources] = ['المصادر: الزباين جايين منين',
  'نفس فكرة الحملات بس مجمعة بالنوع: إعلانات مدفوعة، سوشيال، ChatGPT، بحث جوجل، واتساب، مباشر... لكل متجر ولكل المتاجر مع بعض.',
  'بيقولك فين تحط فلوسك. المصدر اللي متوسط الطلب فيه عالي و% الزباين الجداد فيه عالي يستاهل تزود عليه. «متوسط الأيام لحد الشراء» بيقولك الزبون بياخد قد إيه يفكر قبل ما يشتري: لو كبير، اعمل إعلانات تفكير (Retargeting).'];
SHEET_DOCS[SH.times] = ['أوقات الشراء',
  'الناس بتشتري أكتر أنهي يوم في الأسبوع وأنهي ساعة في اليوم (بتوقيت الشيت).',
  'نزّل إعلاناتك ورسايل الواتساب قبل أكتر الأوقات اللي الناس بتشتري فيها بساعة أو اتنين. والأوقات الميتة ممكن تقلل فيها صرف الإعلانات.'];
SHEET_DOCS[SH.whatsapp] = ['حملات الواتساب: كل رسالة جماعية جابت كام',
  'كل حملة واتساب اتبعتت من Respond في الفترة: اتبعتت لكام، ووصلت لكام، واتقرت كام، وكلفت كام، وجابت كام طلب من الموقع (لما الزبون يدخل من لينك الرسالة)، وكام من الصيدلية (من شيت Respond).',
  'العائد (ROAS) = المبيعات ÷ التكلفة. مثلاً 4 يعني كل دينار صرفته رجّعلك 4. أقل من 1 = خسرانة: غيّر العرض أو الشريحة. عشان مبيعات الموقع تتحسب صح لازم لينك الموقع في الرسالة يكون فيه utm_campaign بنفس اسم الحملة في Respond (مثلاً ?utm_source=whatsapp&utm_campaign=nowair_offers_21_nov).'];
SHEET_DOCS[SH.queries] = ['التقارير الجاهزة من شوبيفاي',
  'قايمة التقارير اللي بتيجي من تحليلات شوبيفاي نفسه (زيارات، نسبة شراء، منتجات، حملات...). كل سطر = شيت باسمه.',
  'علّم على «تشغيل؟» للتقرير اللي عايزه. الكلمة {الفترة} جوه الاستعلام معناها إنه بياخد التاريخ اللي في الإعدادات. التقارير اللي مفيهاش {الفترة} (زي النمو الشهري) بتعرض فترة ثابتة. عايز تقرير جديد؟ اطلبه وأنا أضيفه.'];
SHEET_DOCS[SH.guide] = ['الدليل',
  'شرح كل شيت وكل عمود في مكان واحد.',
  'لو مش فاهم رقم في أي شيت، دوّر على اسم الشيت هنا. وكمان حط الماوس على عنوان أي عمود هتظهرلك ملاحظة بتشرحه.'];

// ======================================================================
// أعمدة كل شيت + شرحها
// ======================================================================
var STORE_COLS = [
  ['اسم المتجر', 'اسم مختصر انت تختاره للمتجر (مثلاً: النوير). هو اللي بيظهر في كل التقارير. لازم يكون مختلف لكل متجر.'],
  ['دومين المتجر', 'عنوان المتجر على شوبيفاي، مثلاً abc123.myshopify.com (الدومين الحقيقي من لوحة شوبيفاي، مش دومين الموقع).'],
  ['Client ID', 'من Shopify Dev Dashboard > التطبيق > Settings. مش سري.'],
  ['Client Secret', 'سري. الصقه هنا مرة واحدة: أول ما تشغّل أي تحديث السكربت بينقله لمخزن آمن ويمسح الخلية.'],
  ['الـ Secret محفوظ؟', 'بيتملى لوحده: Yes يعني الـ Secret متخزن بأمان ومش محتاج تكتبه تاني.'],
  ['العملة', 'بتتملى لوحدها من شوبيفاي لما تعمل «اختبار الاتصال».'],
  ['سعر التحويل', 'كام وحدة من العملة الموحدة = 1 من عملة المتجر. لو نفس العملة اكتب 1. بيُستخدم عشان نجمع مبيعات المتاجر مع بعض.'],
  ['مفعّل؟', 'علّم عليها عشان المتجر يدخل في التحديث. شيل العلامة عشان توقفه مؤقتاً.'],
  ['آخر حالة', 'بتتملى لوحدها: نتيجة آخر تحديث للمتجر ده (OK وعدد الطلبات، أو رسالة الخطأ).'],
  ['رابط اللوجو', 'لينك صورة لوجو المتجر (PNG أو JPG). بيظهر في «الملخص». اختياري.'],
  ['اسم الووركسبيس في Respond', 'اسم الووركسبيس بتاع المتجر ده في Respond.io (مثلاً WorkSpace Nower)، عشان نربط حملات الواتساب بمبيعات الموقع. اختياري.']
];

// k: مفتاح داخلي، الاسم في عمود A، القيمة الافتراضية، الشرح
var GLOBALS = [
  ['currency', 'العملة الموحدة', 'KWD', 'العملة اللي بنحوّل لها مبيعات كل المتاجر عشان نجمعها.'],
  ['from', 'من تاريخ', '', 'أول يوم في الفترة اللي عايز تحللها (مثلاً 2026-11-01). سيبها فاضية عشان تاخد آخر كام يوم.'],
  ['to', 'إلى تاريخ', '', 'آخر يوم في الفترة (مثلاً 2026-11-30). لو فاضية = النهارده.'],
  ['days', 'عدد أيام الطلبات', 30, 'بيُستخدم بس لو «من تاريخ» فاضية: هات آخر كام يوم (مثلاً 30).'],
  ['respond', 'شيت Respond (رابط)', 'https://docs.google.com/spreadsheets/d/1sDHlPe0muLVzjOSINVYDiO4Dl2ApWTlxfaNtjHMI-d4/edit', 'لينك شيت تحليل حملات الواتساب (Respond.io). لو موجود، شيت «حملات الواتساب» بيربط كل حملة بمبيعات الموقع. سيبه فاضي لو مش محتاجه.'],
  ['api', 'API version', '2026-10', 'نسخة Shopify API. سيبها زي ما هي.'],
  ['last', 'آخر تحديث', '', 'بيتملى لوحده: وقت آخر تحديث.'],
  ['status', 'حالة آخر تحديث', '', 'بيتملى لوحده: OK أو رسالة الخطأ.']
];

var ORDER_COLS = [
  ['المتجر', 'اسم المتجر.'],
  ['رقم الطلب', 'رقم الطلب في شوبيفاي.'],
  ['التاريخ', 'يوم الطلب.'],
  ['التاريخ والوقت', 'يوم وساعة الطلب.'],
  ['المبلغ', 'قيمة الطلب بعملة المتجر.'],
  ['العملة', 'عملة المتجر.'],
  ['المبلغ (موحد)', 'قيمة الطلب بالعملة الموحدة = المبلغ × سعر التحويل. ده اللي بنجمعه بين المتاجر.'],
  ['ملغي؟', 'نعم لو الطلب اتلغى. الطلبات الملغية مش بتتحسب في الملخص ولا التحليلات.'],
  ['حالة الدفع', 'PAID = اتدفع، PENDING = لسه، REFUNDED = اترجّع، PARTIALLY_REFUNDED = جزء اترجّع.'],
  ['قناة البيع', 'web = الموقع، pos = الفرع، وغيرهم.'],
  ['زبون جديد؟', 'نعم لو ده أول طلب للزبون ده، لا لو زبون راجع.'],
  ['عدد طلبات الزبون', 'الزبون ده طلب كام مرة من المتجر لحد دلوقتي.'],
  ['إجمالي صرف الزبون', 'الزبون ده صرف كام في المتجر لحد دلوقتي.'],
  ['المصدر (آخر زيارة)', 'الزبون جه منين في آخر زيارة قبل ما يشتري: إعلانات، سوشيال، ChatGPT، جوجل، واتساب، مباشر...'],
  ['المصدر (أول زيارة)', 'الزبون عرفك منين أول مرة.'],
  ['البيانات خلصت؟', 'نعم لو شوبيفاي خلص يحسب الزبون جه منين. لو لا، ممكن المصدر يتغير بعدين.'],
  ['أيام لحد الشراء', 'من أول ما زار الموقع لحد ما اشترى عدّى كام يوم.'],
  ['أول زيارة: الموقع', 'الموقع اللي جه منه أول مرة (Google، Instagram ...).'],
  ['أول زيارة: النوع', 'SEO = بحث مجاني، AD = إعلان، SOCIAL = سوشيال ...'],
  ['أول زيارة: اللينك', 'الصفحة اللي ضغط منها اللينك أول مرة.'],
  ['أول زيارة: utm_source', 'مصدر الحملة في أول زيارة.'],
  ['أول زيارة: utm_medium', 'نوع الحملة في أول زيارة (cpc، social ...).'],
  ['أول زيارة: utm_campaign', 'اسم الحملة في أول زيارة.'],
  ['أول زيارة: أول صفحة', 'أول صفحة فتحها في أول زيارة.'],
  ['آخر زيارة: الموقع', 'الموقع اللي جه منه في آخر زيارة.'],
  ['آخر زيارة: النوع', 'نوع المصدر في آخر زيارة.'],
  ['آخر زيارة: اللينك', 'الصفحة اللي ضغط منها اللينك في آخر زيارة.'],
  ['آخر زيارة: utm_source', 'مصدر الحملة في آخر زيارة.'],
  ['آخر زيارة: utm_medium', 'نوع الحملة في آخر زيارة.'],
  ['آخر زيارة: utm_campaign', 'اسم الحملة في آخر زيارة.'],
  ['آخر زيارة: أول صفحة', 'أول صفحة فتحها في آخر زيارة.'],
  ['من إعلان جوجل؟', 'نعم لو اللينك فيه gclid (يعني من إعلان جوجل).'],
  ['من إعلان فيسبوك/إنستجرام؟', 'نعم لو اللينك فيه fbclid.'],
  ['يوم الأسبوع', 'يوم الطلب (السبت، الحد ...). بيستخدمه شيت «أوقات الشراء».'],
  ['الساعة', 'ساعة الطلب من 0 لـ 23 (مثلاً 21 = 9 بالليل).']
];
// أرقام الأعمدة المستخدمة في المعادلات
var OC = { store: 'A', date: 'C', totalBase: 'G', cancelled: 'H', isNew: 'K', chLast: 'N', weekday: 'AH', hour: 'AI', total: 'E' };

var QUERY_COLS = [
  ['اسم الشيت', 'اسم الشيت اللي التقرير هيتكتب فيه (بيتعمل لوحده).'],
  ['ShopifyQL', 'الاستعلام بلغة شوبيفاي. {الفترة} = التاريخ اللي في الإعدادات.'],
  ['تشغيل؟', 'علّم عليها عشان التقرير يتحدث.'],
  ['المتجر', '«الكل» = كل المتاجر المفعّلة (والنتيجة فيها عمود المتجر)، أو اكتب اسم متجر واحد.'],
  ['الحالة', 'بتتملى لوحدها: OK وعدد الصفوف، أو الخطأ.'],
  ['بيعرض إيه', 'شرح التقرير بكلام بسيط (بيظهر فوق شيت التقرير).'],
  ['تستفيد منه إزاي', 'إزاي تاخد منه قرار (بيظهر فوق شيت التقرير).']
];

// التقارير الجاهزة: [اسم الشيت، الاستعلام، بيعرض إيه، تستفيد منه إزاي]
var DEFAULT_QUERIES = [
  ['نمو شهري', 'FROM sales SHOW total_sales, net_sales, orders, average_order_value GROUP BY month SINCE -12m UNTIL today ORDER BY month',
    'كل شهر باع بكام وكام طلب، لآخر 12 شهر (فترة ثابتة، مش بتتأثر بالتاريخ اللي في الإعدادات). «صافي المبيعات» = بعد الخصومات والمرتجعات.',
    'قارن كل شهر باللي قبله. الشهر الحالي لسه مخلصش فطبيعي يبان أقل. شهر طالع صفر؟ غالباً كان فيه طلب واترجّع (بص على النمو الأسبوعي تلاقي رقم بالموجب ونفسه بالسالب).'],
  ['نمو أسبوعي', 'FROM sales SHOW total_sales, orders, average_order_value GROUP BY week SINCE -6m UNTIL today ORDER BY week',
    'كل أسبوع باع بكام وكام طلب ومتوسط الطلب، لآخر 6 شهور. التاريخ = أول يوم في الأسبوع.',
    'كل أسبوع بص على آخر سطر: لو أقل من اللي قبله اسأل نفسك إيه اللي اتغير (حملة وقفت؟ عرض خلص؟). رقم بالسالب = فلوس اترجعت أكتر من اللي اتباع في الأسبوع ده.'],
  ['مبيعات يومية (شوبيفاي)', 'FROM sales SHOW total_sales, net_sales, orders, average_order_value GROUP BY day ' + REPORT_PLACEHOLDER + ' ORDER BY day',
    'مبيعات كل يوم من حسابات شوبيفاي الرسمية (المرتجعات محسوبة فيها).',
    'لو رقمها مختلف شوية عن شيت «المبيعات اليومية» ده طبيعي: هنا المرتجعات بتتخصم في يوم الإرجاع.'],
  ['الزيارات حسب المصدر', 'FROM sessions SHOW sessions, conversion_rate, added_to_cart_rate GROUP BY referrer_name, referring_medium, traffic_type ' + REPORT_PLACEHOLDER + ' ORDER BY sessions DESC',
    'كل موقع جاب كام زيارة، وكام % منهم اشتروا، وكام % حطوا حاجة في السلة. «ذكاء اصطناعي» = ChatGPT وأمثاله. «غير معروف» في اسم الموقع = شوبيفاي عارف النوع بس مش عارف الموقع بالظبط (زي اللي كتب اللينك بإيده).',
    'حط فلوس الإعلانات في المصادر اللي «نسبة الشراء» فيها عالية. مثال: لو إنستجرام المدفوع 1.3% وجوجل المدفوع 0.5%، يبقى إنستجرام بيجيب زباين أحسن بنفس عدد الزيارات.'],
  ['الموبايل والكمبيوتر', 'FROM sessions SHOW sessions, conversion_rate, sessions_that_completed_checkout, average_session_duration GROUP BY referrer_source, session_device_type HAVING sessions > 10 ' + REPORT_PLACEHOLDER + ' ORDER BY sessions DESC LIMIT 50',
    'نفس المصادر مقسمة موبايل وكمبيوتر، وكام زيارة انتهت بشراء، والزائر قعد قد إيه (بالثانية).',
    'لو أغلب الشراء من الموبايل، أي تعديل في الموقع جرّبه على الموبايل الأول. زيارات كمبيوتر كتير ومدتها طويلة جداً ومفيهاش شراء غالباً فريق الشغل نفسه أو بوتات.'],
  ['زيارات ChatGPT', 'FROM sessions SHOW sessions, conversion_rate, sessions_that_completed_checkout WHERE referrer_domain CONTAINS \'chatgpt\' OR utm_source CONTAINS \'chatgpt\' TIMESERIES day ' + REPORT_PLACEHOLDER,
    'كل يوم ChatGPT جاب كام زيارة وكام واحد منهم اشترى.',
    'ChatGPT بيرشح منتجاتك ببلاش. عشان يرشحها أكتر: خلي وصف المنتجات واضح ومفصّل (المكونات، الاستخدام، لمين). الرقم الحقيقي غالباً أكبر شوية، لأن جزء من زيارات ChatGPT بيتحسب «مباشر».'],
  ['قنوات الذكاء الاصطناعي', 'FROM sessions SHOW sessions, conversion_rate WHERE referring_medium = \'Agentic\' GROUP BY agentic_referring_channel ' + REPORT_PLACEHOLDER,
    'كل مساعد ذكاء اصطناعي (ChatGPT، Copilot، Meta AI) جاب كام زيارة ونسبة الشراء منه.',
    'لو ظهر مساعد جديد بيجيب زيارات، ركّز عليه. لو سطر واحد بس (ChatGPT)، يبقى هو الوحيد اللي بيرشحك حالياً.'],
  ['قمع الحملات', 'FROM sessions SHOW sessions, added_to_cart_rate, reached_checkout_rate, conversion_rate GROUP BY utm_source, utm_campaign ' + REPORT_PLACEHOLDER + ' ORDER BY sessions DESC',
    'لكل حملة (من الـ UTM): كام زيارة، وكام % حط حاجة في السلة، وكام % وصل لصفحة الدفع، وكام % اشترى فعلاً. «غير معروف» = زيارات لينكها مفيهوش UTM. «—» = محدش وصل للمرحلة دي.',
    'بيقولك الحملة بتقع فين: «السلة» قليلة = الإعلان أو الصفحة مش مقنعين. وصلوا للدفع ومكملوش = مشكلة في الشحن أو السعر أو طرق الدفع.'],
  ['صفحات الدخول', 'FROM sessions SHOW sessions, bounce_rate, conversion_rate WHERE human_or_bot_session = \'human\' GROUP BY landing_page_path ' + REPORT_PLACEHOLDER + ' ORDER BY sessions DESC LIMIT 20',
    'أكتر 20 صفحة الناس بيدخلوا منها الموقع (زوار حقيقيين بس)، و«الخروج السريع» = كام % خرج من غير ما يعمل حاجة، ونسبة الشراء.',
    'صفحة عليها زيارات كتير ونسبة شراء قليلة أو خروج سريع عالي (فوق 60%) محتاجة تتصلّح: السعر، الصور، الوصف، المخزون. ولو الإعلانات بتودي على صفحة بحث، خليها تودي على صفحة المنتج أو العرض نفسه.'],
  ['قمع الشراء اليومي', 'FROM sessions SHOW sessions, added_to_cart_rate, reached_checkout_rate, conversion_rate TIMESERIES day ' + REPORT_PLACEHOLDER,
    'كل يوم: الزيارات ← كام % حط في السلة ← كام % وصل للدفع ← كام % اشترى.',
    'لو نسبة وقعت فجأة في يوم معين، غالباً فيه مشكلة: الدفع واقف، منتج خلص، كود خصم بايظ. ده أسرع مكان تكتشف فيه المشاكل دي.'],
  ['الزيارات اليومية', 'FROM sessions SHOW sessions, online_store_visitors, conversion_rate TIMESERIES day ' + REPORT_PLACEHOLDER,
    'كام زيارة وكام زائر (شخص) كل يوم، ونسبة الشراء.',
    'لو الزيارات ثابتة والمبيعات نازلة = المشكلة في الموقع أو الأسعار. لو الزيارات نفسها نازلة = المشكلة في الإعلانات.'],
  ['أكتر المنتجات مبيعاً', 'FROM sales SHOW net_sales, orders GROUP BY product_title ' + REPORT_PLACEHOLDER + ' ORDER BY net_sales DESC LIMIT 20',
    'أكتر 20 منتج جابوا فلوس في الفترة، وكام طلب فيهم كل منتج.',
    'دول المنتجات اللي تعمل عليها إعلانات وعروض «اشتري 2»، وتتأكد إن مخزونها مايخلصش.'],
  ['الزيارات حسب الدولة', 'FROM sessions SHOW sessions, conversion_rate GROUP BY session_country ' + REPORT_PLACEHOLDER + ' ORDER BY sessions DESC LIMIT 20',
    'الزيارات ونسبة الشراء من كل دولة.',
    'لو فيه زيارات من دول مش بتوصلها ومفيهاش شراء، اقفلها من إعدادات الإعلانات عشان الفلوس متضيعش.'],
  ['المبيعات حسب القناة', 'FROM sales SHOW total_sales, orders GROUP BY sales_channel ' + REPORT_PLACEHOLDER + ' ORDER BY total_sales DESC',
    'المبيعات مقسمة حسب مكان البيع: الموقع، الفرع، ChatGPT ...',
    'بيقولك أنهي قناة بيع هي الأساس، ولو فيه قناة جديدة بدأت تبيع.'],
  ['الخصومات والمرتجعات', 'FROM sales SHOW gross_sales, discounts, returns, net_sales GROUP BY month SINCE -12m UNTIL today ORDER BY month',
    'كل شهر: المبيعات قبل أي حاجة، وكام راح خصومات، وكام اترجّع، والصافي.',
    'لو الخصومات بتاكل جزء كبير من المبيعات، راجع العروض. ولو المرتجعات عالية، شوف أنهي منتجات بترجع.']
];

// ترجمة أعمدة تقارير شوبيفاي للعربي
var COL_AR = {
  month: 'الشهر', week: 'الأسبوع', day: 'اليوم', total_sales: 'إجمالي المبيعات', net_sales: 'صافي المبيعات',
  gross_sales: 'المبيعات قبل الخصم', discounts: 'الخصومات', returns: 'المرتجعات', orders: 'الطلبات',
  average_order_value: 'متوسط قيمة الطلب', sessions: 'الزيارات', conversion_rate: 'نسبة الشراء',
  added_to_cart_rate: 'نسبة الإضافة للسلة', reached_checkout_rate: 'نسبة الوصول للدفع',
  checkout_conversion_rate: 'نسبة إتمام الدفع', referrer_name: 'الموقع', referring_medium: 'نوع المصدر',
  traffic_type: 'مدفوع ولا مجاني', referrer_source: 'المصدر', session_device_type: 'الجهاز',
  sessions_that_completed_checkout: 'زيارات انتهت بشراء', average_session_duration: 'متوسط مدة الزيارة (ثانية)',
  agentic_referring_channel: 'المساعد', utm_source: 'مصدر الحملة (utm_source)', utm_campaign: 'اسم الحملة (utm_campaign)',
  landing_page_path: 'صفحة الدخول', bounce_rate: 'نسبة الخروج السريع', online_store_visitors: 'عدد الزوار',
  product_title: 'المنتج', session_country: 'الدولة', sales_channel: 'قناة البيع', referrer_domain: 'دومين المصدر'
};
var VALUE_AR = {
  direct: 'مباشر', social: 'سوشيال', search: 'بحث', paid: 'مدفوع', organic: 'مجاني', unknown: UNKNOWN,
  mobile: 'موبايل', desktop: 'كمبيوتر', tablet: 'تابلت', agentic: 'ذكاء اصطناعي', email: 'إيميل', other: 'تاني'
};
var VALUE_AR_COLS = ['referring_medium', 'traffic_type', 'referrer_source', 'session_device_type'];

// ======================================================================
// القائمة
// ======================================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Shopify')
    .addItem('1) تجهيز / ترقية الشيت', 'setupSheets')
    .addItem('2) اختبار الاتصال بكل المتاجر', 'testConnection')
    .addSeparator()
    .addItem('تحديث كل البيانات', 'refreshAll')
    .addItem('تحديث الطلبات والتحليلات بس', 'refreshOrdersAndAnalysis')
    .addItem('تحديث التقارير الجاهزة بس', 'refreshQueries')
    .addSeparator()
    .addItem('تفعيل التحديث التلقائي يومياً', 'installDailyTrigger')
    .addItem('مسح كل الـ Secrets المحفوظة', 'clearSavedSecrets')
    .addToUi();
}

// ======================================================================
// تجهيز / ترقية (آمن تشغله أكتر من مرة)
// ======================================================================
function setupSheets() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(OLD_NAMES).forEach(function (oldName) {
    var sh = ss.getSheetByName(oldName);
    if (sh && !ss.getSheetByName(OLD_NAMES[oldName])) sh.setName(OLD_NAMES[oldName]);
  });
  setupSettings_(ss);
  setupQueries_(ss);
  [SH.dash, SH.daily, SH.orders, SH.campaigns, SH.sources, SH.times, SH.whatsapp].forEach(function (n) {
    var sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0 || String(sh.getRange(1, 1).getValue()).indexOf(SHEET_DOCS[n][0]) !== 0) {
      sh.clear();
      sh.setRightToLeft(true);
      docBlock_(sh, 1, 1, 10, SHEET_DOCS[n]);
      sh.getRange(HDR, 1).setValue('لسه مفيش بيانات: من قائمة Shopify اختار «تحديث كل البيانات».');
    }
  });
  var old = ss.getSheetByName('Orders_Attribution');
  if (old) ss.deleteSheet(old);
  buildGuide_(ss);
  orderSheets_(ss);
  ss.setActiveSheet(ss.getSheetByName(SH.settings));
  toast_('تمام. راجع الإعدادات (التاريخ والمتاجر) وبعدين اختار «تحديث كل البيانات».');
}

function orderSheets_(ss) {
  var order = [SH.dash, SH.settings, SH.campaigns, SH.whatsapp, SH.sources, SH.times, SH.daily, SH.orders, SH.queries];
  DEFAULT_QUERIES.forEach(function (q) { order.push(q[0]); });
  order.push(SH.guide);
  var pos = 1;
  order.forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(pos++); }
  });
}

function setupSettings_(ss) {
  var sh = ss.getSheetByName(SH.settings);
  var old = null;
  // النسخة الأولى (متجر واحد): ننقله كأول متجر
  if (sh && String(sh.getRange('A1').getValue()) !== STORE_COLS[0][0]) {
    var v = sh.getRange('B2:B6').getValues().map(first_);
    old = { shop: String(v[0] || '').trim(), clientId: String(v[1] || '').trim() };
    sh.setName('Settings_old_' + Date.now());
    sh = null;
  }
  if (!sh) {
    sh = ss.insertSheet(SH.settings, 0);
    sh.setRightToLeft(true);
    var r0 = STORE_FIRST_ROW;
    sh.getRange(r0, 8, MAX_STORES, 1).insertCheckboxes();
    sh.getRange(r0, 7, MAX_STORES, 1).setValue(1);
    for (var i = 0; i < MAX_STORES; i++) sh.getRange(r0 + i, 1).setValue('متجر ' + (i + 1));
    sh.getRange(r0, 8, 3, 1).check();
    sh.getRange(r0 + 3, 8, MAX_STORES - 3, 1).uncheck();
    if (old && old.shop) {
      sh.getRange(r0, 1, 1, 3).setValues([['متجر 1', old.shop, old.clientId]]);
      var props = PropertiesService.getScriptProperties();
      var oldSecret = props.getProperty('SHOPIFY_CLIENT_SECRET');
      if (oldSecret) {
        props.setProperty(secretKey_(cleanShop_(old.shop)), oldSecret);
        props.deleteProperty('SHOPIFY_CLIENT_SECRET');
      }
    }
    sh.getRange(G_ROW - 1, 1, 1, 2).setValues([['إعدادات عامة', 'القيمة']]);
    GLOBALS.forEach(function (g, i) { writeGlobal_(sh, G_ROW + i, g); });
  }
  var hdr = sh.getRange(1, 1, 1, STORE_COLS.length);
  hdr.setValues([STORE_COLS.map(first_)]).setFontWeight('bold').setBackground(HEADER_BG).setFontColor(HEADER_FG).setWrap(true);
  hdr.setNotes([STORE_COLS.map(function (c) { return c[1]; })]);
  sh.setFrozenRows(1);
  ensureGlobals_(sh);
  var n = storeRowCount_(sh);
  sh.getRange(STORE_FIRST_ROW, 5, n, 2).setBackground('#f3f3f3');
  sh.getRange(STORE_FIRST_ROW, 9, n, 1).setBackground('#f3f3f3');
  var gHdr = findLabelRow_(sh, 'إعدادات عامة');
  if (gHdr) sh.getRange(gHdr, 1, 1, 2).setFontWeight('bold').setBackground(HEADER_BG).setFontColor(HEADER_FG);
  sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 220); sh.setColumnWidths(3, 2, 180);
  sh.setColumnWidths(5, 4, 100); sh.setColumnWidth(9, 260);
  // الشرح جنب الجدول (عمود K) عشان مايدخلش في البيانات
  sh.setColumnWidth(10, 220); sh.setColumnWidth(11, 170);
  docBlock_(sh, 1, 13, 4, SHEET_DOCS[SH.settings]);
  sh.setColumnWidths(13, 4, 130);
}

function writeGlobal_(sh, row, g) {
  sh.getRange(row, 1).setValue(g[1]).setNote(g[3]).setFontWeight('bold');
  var c = sh.getRange(row, 2);
  if (g[0] === 'from' || g[0] === 'to') {
    c.setNumberFormat('yyyy-mm-dd')
     .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false)
       .setHelpText('اكتب تاريخ زي 2026-11-01 أو سيبها فاضية').build());
  } else {
    c.setNumberFormat('@');
  }
  if (g[2] !== '') c.setValue(String(g[2]));
  c.setNote(g[3]);
  if (g[0] === 'last' || g[0] === 'status') c.setBackground('#f3f3f3');
  if (g[0] === 'from' || g[0] === 'to') c.setBackground('#fff2cc');
}

/** بيضيف أي إعداد عام ناقص (زي «من تاريخ» و«إلى تاريخ») من غير ما يلمس الباقي. */
function ensureGlobals_(sh) {
  var rows = globalRows_(sh, true);
  var last = 0;
  GLOBALS.forEach(function (g) { if (rows[g[0]]) last = Math.max(last, rows[g[0]]); });
  if (!last) {
    var h = findLabelRow_(sh, 'إعدادات عامة');
    if (!h) { h = Math.max(sh.getLastRow(), STORE_FIRST_ROW + MAX_STORES) + 2; sh.getRange(h, 1, 1, 2).setValues([['إعدادات عامة', 'القيمة']]); }
    last = h;
  }
  // الإعدادات الناقصة بتتحط بعد «العملة الموحدة» لو موجودة، عشان التاريخ يبقى فوق
  var anchor = rows.currency || last;
  GLOBALS.forEach(function (g) {
    if (rows[g[0]]) { // موجود: نتأكد من شكله بس
      var c = sh.getRange(rows[g[0]], 2);
      if (g[0] === 'api' && c.getValue() instanceof Date) c.setNumberFormat('@').setValue('2026-10');
      return;
    }
    sh.insertRowAfter(anchor);
    writeGlobal_(sh, anchor + 1, g);
    rows = globalRows_(sh, true);
    anchor = anchor + 1;
  });
}

// ---------------- التقارير الجاهزة (شيت التقارير) ----------------
function setupQueries_(ss) {
  var sh = ss.getSheetByName(SH.queries);
  var custom = [];
  var known = {};
  OLD_REPORT_NAMES.forEach(function (n) { known[n] = true; });
  DEFAULT_QUERIES.forEach(function (q) { known[q[0]] = true; });
  if (sh && sh.getLastRow() > 1) {
    var lastCol = Math.max(sh.getLastColumn(), 7);
    var data = sh.getRange(1, 1, sh.getLastRow(), lastCol).getValues();
    var oldLayout = String(data[0][3]) !== 'المتجر';  // النسخة الأولى مفيهاش عمود المتجر
    data.slice(1).forEach(function (r) {
      var name = String(r[0] || '').trim();
      if (!name || known[name]) return;
      custom.push(oldLayout ? [name, r[1], r[2], 'الكل', '', '', ''] : [name, r[1], r[2], r[3] || 'الكل', '', r[5] || '', r[6] || '']);
    });
  }
  // نمسح شيتات نتايج التقارير القديمة (الإنجليزي) لأنها هتتعمل من جديد بالعربي
  OLD_REPORT_NAMES.forEach(function (n) { var s = ss.getSheetByName(n); if (s) ss.deleteSheet(s); });
  if (!sh) sh = ss.insertSheet(SH.queries);
  sh.clear();
  sh.setRightToLeft(true);
  var rows = DEFAULT_QUERIES.map(function (q) { return [q[0], q[1], true, 'الكل', '', q[2], q[3]]; }).concat(custom);
  sh.getRange(1, 1, 1, QUERY_COLS.length).setValues([QUERY_COLS.map(first_)])
    .setNotes([QUERY_COLS.map(function (c) { return c[1]; })]).setFontWeight('bold').setBackground(HEADER_BG).setFontColor(HEADER_FG);
  sh.getRange(2, 1, rows.length, QUERY_COLS.length).setValues(rows).setWrap(true).setVerticalAlignment('top');
  sh.getRange(2, 3, rows.length, 1).insertCheckboxes();
  rows.forEach(function (r, i) { sh.getRange(i + 2, 3).setValue(r[2] === true || String(r[2]).toUpperCase() === 'TRUE'); });
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 170); sh.setColumnWidth(2, 380); sh.setColumnWidth(3, 60); sh.setColumnWidth(4, 70);
  sh.setColumnWidth(5, 200); sh.setColumnWidth(6, 320); sh.setColumnWidth(7, 320);
  docBlock_(sh, 1, 9, 4, SHEET_DOCS[SH.queries]);
  sh.setColumnWidths(9, 4, 130);
}

// ======================================================================
// قراءة الإعدادات
// ======================================================================
function cleanShop_(x) {
  return String(x || '').trim().toLowerCase()
    .replace(/^https?:\/\//, '').replace(/\.myshopify\.com.*$/, '').replace(/\/.*$/, '');
}
function secretKey_(shop) { return 'SECRET_' + shop; }

function colA_(sh) {
  return sh.getRange(1, 1, Math.max(sh.getLastRow(), 30), 1).getValues().map(function (r) { return String(r[0]).trim(); });
}
function findLabelRow_(sh, label) {
  var i = colA_(sh).indexOf(label);
  return i >= 0 ? i + 1 : 0;
}
/** أرقام صفوف الإعدادات العامة بالاسم، عشان لو اتمسح أو اتضاف صف مايبوظش حاجة. */
function globalRows_(sh, allowMissing) {
  var a = colA_(sh), out = {};
  GLOBALS.forEach(function (g) {
    var i = a.indexOf(g[1]);
    if (i >= 0) out[g[0]] = i + 1;
    else if (!allowMissing) throw new Error('ناقص صف «' + g[1] + '» في الإعدادات. من قائمة Shopify اختار «1) تجهيز / ترقية الشيت».');
  });
  return out;
}
/** عدد صفوف المتاجر: من صف 2 لحد قبل «إعدادات عامة». */
function storeRowCount_(sh) {
  var h = findLabelRow_(sh, 'إعدادات عامة');
  var n = h > 0 ? h - STORE_FIRST_ROW : MAX_STORES;
  return Math.max(1, Math.min(n, MAX_STORES));
}

function settingsSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(SH.settings);
  if (!sh || String(sh.getRange('A1').getValue()) !== STORE_COLS[0][0]) {
    throw new Error('شيت «الإعدادات» مش متجهز. من قائمة Shopify اختار «1) تجهيز / ترقية الشيت».');
  }
  return sh;
}

function getGlobals_() {
  var sh = settingsSheet_();
  var rows = globalRows_(sh);
  var v = {};
  GLOBALS.forEach(function (g) { v[g[0]] = sh.getRange(rows[g[0]], 2).getValue(); });
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  if (v.api instanceof Date) v.api = Utilities.formatDate(v.api, tz, 'yyyy-MM');
  if (v.currency instanceof Date) v.currency = '';
  return {
    baseCurrency: String(v.currency || 'KWD').trim(),
    from: v.from, to: v.to,
    days: Number(v.days) || 30,
    apiVersion: String(v.api || '2026-10').trim(),
    respond: String(v.respond || '').trim()
  };
}

/** الفترة المختارة + الفترة اللي قبلها بنفس الطول. كل التواريخ نص yyyy-MM-dd ورقم يوم (serial). */
function getPeriod_() {
  var g = getGlobals_();
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  var today = dateSerial_(new Date(), tz);
  var to = toSerial_(g.to, tz) || today;
  var from = toSerial_(g.from, tz) || (to - g.days + 1);
  if (from > to) throw new Error('«من تاريخ» بعد «إلى تاريخ» في الإعدادات. صلّحهم.');
  var len = to - from + 1;
  return {
    from: from, to: to, len: len,
    fromStr: serialStr_(from), toStr: serialStr_(to),
    prevFrom: from - len, prevTo: from - 1,
    prevFromStr: serialStr_(from - len), prevToStr: serialStr_(from - 1),
    base: g.baseCurrency,
    label: serialStr_(from) + ' ← ' + serialStr_(to) + ' (' + len + ' يوم)'
  };
}

/** بترجع المتاجر المفعّلة. بتنقل أي Secret مكتوب في الشيت للمخزن الآمن وتمسحه. */
function getStores_(includeInactive) {
  var sh = settingsSheet_();
  var g = getGlobals_();
  var props = PropertiesService.getScriptProperties();
  var rows = sh.getRange(STORE_FIRST_ROW, 1, storeRowCount_(sh), STORE_COLS.length).getValues();
  var stores = [], seen = {};
  rows.forEach(function (r, i) {
    var row = STORE_FIRST_ROW + i;
    var name = String(r[0] || '').trim();
    var shop = cleanShop_(r[1]);
    if (!shop) return;
    var typed = String(r[3] || '').trim();
    if (typed) {
      props.setProperty(secretKey_(shop), typed);
      sh.getRange(row, 4).clearContent();
      CacheService.getScriptCache().remove('token_' + shop);
    }
    var secret = props.getProperty(secretKey_(shop));
    sh.getRange(row, 5).setValue(secret ? 'Yes (stored securely)' : 'No');
    var active = r[7] === true || String(r[7]).toUpperCase() === 'TRUE';
    if (!active && !includeInactive) return;
    if (!name) name = shop;
    if (seen[name]) throw new Error('اسم المتجر «' + name + '» متكرر. لازم كل متجر ياخد اسم مختلف.');
    seen[name] = true;
    stores.push({
      row: row, name: name, shop: shop, clientId: String(r[2] || '').trim(), secret: secret,
      currency: String(r[5] || '').trim(), rate: r[6] === '' || r[6] === null ? 1 : Number(r[6]),
      logo: String(r[9] || '').trim(), workspace: String(r[10] || '').trim(),
      apiVersion: g.apiVersion
    });
  });
  if (!stores.length) throw new Error('مفيش متاجر مفعّلة في الإعدادات. علّم على «مفعّل؟» قدام متجر واحد على الأقل.');
  return stores;
}

function checkStore_(s) {
  if (!s.clientId) throw new Error('ناقص Client ID (الإعدادات!C' + s.row + ')');
  if (!s.secret) throw new Error('ناقص Client Secret: الصقه في الإعدادات!D' + s.row + ' وشغّل تاني');
  if (isNaN(s.rate) || s.rate <= 0) throw new Error('سعر التحويل غلط في الإعدادات!G' + s.row);
}

function setStoreStatus_(s, msg) { settingsSheet_().getRange(s.row, 9).setValue(msg + '  (' + now_() + ')'); }

function clearSavedSecrets() {
  var props = PropertiesService.getScriptProperties();
  Object.keys(props.getProperties()).forEach(function (k) {
    if (k.indexOf('SECRET_') === 0 || k === 'SHOPIFY_CLIENT_SECRET') props.deleteProperty(k);
  });
  try { CacheService.getScriptCache().removeAll(getStores_(true).map(function (s) { return 'token_' + s.shop; })); } catch (e) {}
  var st = settingsSheet_();
  st.getRange(STORE_FIRST_ROW, 5, storeRowCount_(st), 1).setValue('No');
  toast_('اتمسحت كل الـ Secrets. لازم تلصقهم تاني في عمود D.');
}

// ======================================================================
// Auth: client credentials grant (التوكن صالح ~24 ساعة، بنخزنه لكل متجر)
// ======================================================================
function getToken_(s) {
  var cache = CacheService.getScriptCache();
  var cached = cache.get('token_' + s.shop);
  if (cached) return cached;
  checkStore_(s);
  var res = UrlFetchApp.fetch('https://' + s.shop + '.myshopify.com/admin/oauth/access_token', {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    payload: { grant_type: 'client_credentials', client_id: s.clientId, client_secret: s.secret },
    muteHttpExceptions: true, followRedirects: false
  });
  var code = res.getResponseCode();
  var body = res.getContentText();
  if (code === 301 || code === 302) throw new Error('الدومين بيعمل تحويل. اكتب الدومين الحقيقي xxxx.myshopify.com (من لوحة شوبيفاي > Settings > Domains)');
  if (code !== 200) throw new Error('فشل الحصول على التوكن (HTTP ' + code + '): ' + (body.slice(0, 300) || '(رد فاضي)'));
  var json = parseJson_(res, 'التوكن');
  if (!json.access_token) throw new Error('رد التوكن مفيهوش access_token: ' + body.slice(0, 300));
  var ttl = Math.max(Math.min(Number(json.expires_in || 3600) - 300, 21600), 60); // أقصى كاش 6 ساعات
  cache.put('token_' + s.shop, json.access_token, ttl);
  cache.put('scope_' + s.shop, String(json.scope || ''), ttl);
  return json.access_token;
}

// ======================================================================
// GraphQL
// ======================================================================
function gql_(s, query, variables) {
  var token = getToken_(s);
  var url = 'https://' + s.shop + '.myshopify.com/admin/api/' + s.apiVersion + '/graphql.json';
  var versions = ['2026-10', '2026-07', '2026-04', '2026-01'].filter(function (v) { return v !== s.apiVersion; });
  for (var attempt = 0; attempt < 4; attempt++) {
    var res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'X-Shopify-Access-Token': token, 'Accept': 'application/json' },
      payload: JSON.stringify({ query: query, variables: variables || {} }),
      muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    if (code === 429 || code >= 500) { Utilities.sleep(2000 * (attempt + 1)); continue; }
    if (code === 401 && attempt === 0) { CacheService.getScriptCache().remove('token_' + s.shop); token = getToken_(s); continue; }
    if ((code === 406 || code === 404) && versions.length) {
      url = 'https://' + s.shop + '.myshopify.com/admin/api/' + versions.shift() + '/graphql.json';
      attempt--; continue;
    }
    if (code !== 200) {
      var hint = code === 401 ? 'التوكن مرفوض' :
                 code === 402 ? 'المتجر مقفول أو عليه مشكلة دفع' :
                 code === 403 ? 'التطبيق ناقصه صلاحيات (read_reports / read_orders) أو موافقة Level 2' :
                 code === 404 ? 'اسم المتجر أو الـ API version غلط' :
                 code === 406 ? 'شوبيفاي رفض شكل الطلب (Not Acceptable)' :
                 code === 423 ? 'المتجر مقفول (locked)' : '';
      throw new Error('GraphQL HTTP ' + code + (hint ? ' - ' + hint : '') + ': ' + (res.getContentText().slice(0, 300) || '(رد فاضي)'));
    }
    var json = parseJson_(res, 'GraphQL');
    if (json.errors) {
      if (JSON.stringify(json.errors).indexOf('THROTTLED') >= 0) { Utilities.sleep(2000 * (attempt + 1)); continue; }
      throw new Error(JSON.stringify(json.errors).slice(0, 500));
    }
    return json.data;
  }
  throw new Error('Shopify مش بيرد بعد كذا محاولة');
}


// ======================================================================
// اختبار الاتصال
// ======================================================================
function testConnection() {
  var stores = getStores_();
  var ok = 0;
  stores.forEach(function (s) {
    try {
      CacheService.getScriptCache().removeAll(['token_' + s.shop, 'scope_' + s.shop]);
      getToken_(s);
      var scopes = CacheService.getScriptCache().get('scope_' + s.shop) || '(none)';
      var d = gql_(s, '{ shop { name myshopifyDomain currencyCode } }').shop;
      settingsSheet_().getRange(s.row, 6).setValue(d.currencyCode);
      setStoreStatus_(s, 'متصل: ' + d.name + ' - ' + d.myshopifyDomain + ' - ' + d.currencyCode + ' | الصلاحيات: ' + scopes);
      ok++;
    } catch (e) { setStoreStatus_(s, 'خطأ: ' + e.message); }
  });
  setStatus_('اختبار الاتصال: ' + ok + ' من ' + stores.length + ' متاجر شغالة. التفاصيل في عمود «آخر حالة».');
}

// ======================================================================
// الطلبات
// ======================================================================
var T0 = Date.now();
function timeLeft_() { return 330000 - (Date.now() - T0); } // جوجل بيوقف السكربت بعد 6 دقايق

var ORDERS_GQL =
  'query($cursor: String, $q: String) { orders(first: 100, after: $cursor, query: $q, sortKey: CREATED_AT, reverse: true) {' +
  ' nodes { name createdAt cancelledAt displayFinancialStatus sourceName' +
  '  totalPriceSet { shopMoney { amount currencyCode } }' +
  '  customer { id numberOfOrders amountSpent { amount } }' +
  '  customerJourneySummary { ready daysToConversion customerOrderIndex' +
  '   firstVisit { source sourceType referrerUrl landingPage utmParameters { source medium campaign } }' +
  '   lastVisit { source sourceType referrerUrl landingPage utmParameters { source medium campaign } } } }' +
  ' pageInfo { hasNextPage endCursor } } }';

/** بترجع طلبات المتجر في الفترة كـ objects. */
function fetchOrders_(s, p, tz) {
  checkStore_(s);
  var q = 'created_at:>=' + p.fromStr + ' created_at:<' + serialStr_(p.to + 1);
  var out = [], cursor = null, partial = false;
  do {
    if (timeLeft_() < 60000) { partial = true; break; }
    var res = gql_(s, ORDERS_GQL, { cursor: cursor, q: q }).orders;
    res.nodes.forEach(function (o) {
      var j = o.customerJourneySummary || {};
      var f = j.firstVisit || {}, l = j.lastVisit || {};
      var created = new Date(o.createdAt);
      var total = Number(o.totalPriceSet.shopMoney.amount);
      out.push({
        store: s.name, name: o.name, date: dateSerial_(created, tz),
        dt: Utilities.formatDate(created, tz, 'yyyy-MM-dd HH:mm'),
        total: total, currency: o.totalPriceSet.shopMoney.currencyCode, base: round3_(total * s.rate),
        cancelled: !!o.cancelledAt, pay: o.displayFinancialStatus || '', channel: o.sourceName || '',
        isNew: j.customerOrderIndex === 1 ? YES : (j.customerOrderIndex ? NO : ''),
        custOrders: o.customer ? o.customer.numberOfOrders : '',
        custSpent: o.customer ? Number(o.customer.amountSpent.amount) : '',
        ready: j.ready === true, days: j.daysToConversion == null ? '' : j.daysToConversion,
        first: visit_(f), last: visit_(l),
        weekday: WEEKDAYS[Number(Utilities.formatDate(created, tz, 'u')) - 1],
        hour: Number(Utilities.formatDate(created, tz, 'H'))
      });
    });
    cursor = res.pageInfo.hasNextPage ? res.pageInfo.endCursor : null;
  } while (cursor);
  return { orders: out, partial: partial };
}

function visit_(v) {
  var u = v.utmParameters || {};
  var src = v.source && !/^an unknown source$/i.test(v.source) ? v.source : '';
  var x = {
    source: src, type: v.sourceType || '', ref: v.referrerUrl || '', landing: v.landingPage || '',
    utmSource: u.source || '', utmMedium: u.medium || '', utmCampaign: u.campaign || ''
  };
  x.group = channelGroup_(x);
  return x;
}

/** تصنيف مبسط لمصدر الزيارة. */
function channelGroup_(v) {
  var all = [v.source, v.ref, v.utmSource, v.utmMedium, v.utmCampaign].join(' ').toLowerCase();
  var land = String(v.landing || '').toLowerCase();
  if (!v.source && !v.ref && !v.utmSource) return CH.unknown;
  if (/chatgpt|openai|perplexity|copilot|gemini|claude\.ai|meta\.ai/.test(all)) return CH.ai;
  if (/whatsapp|wa\.me|\bsms\b|respond/.test(all)) return CH.wa;
  if (/email|newsletter|klaviyo|mailchimp/.test(all) || v.type === 'NEWSLETTER') return CH.email;
  var social = /facebook|instagram|tiktok|snapchat|twitter|x\.com|youtube|pinterest|linkedin|\bfb\b|\big\b/.test(all);
  var searchEng = /google|bing|yahoo|duckduckgo/.test(all);
  var paid = /cpc|ppc|paid|\bads?\b/.test(all) || v.type === 'AD' || /[?&](gclid|fbclid|ttclid)=/.test(land) ||
    ((social || searchEng) && v.utmCampaign && !/organic/.test(all));
  if (paid) return CH.paid;
  if (searchEng) return CH.search;
  if (social) return CH.social;
  if (/direct/.test(all)) return CH.direct;
  if (v.utmSource) return CH.utm;
  return CH.other;
}

function orderRow_(o) {
  var f = o.first, l = o.last, dash = function (x) { return x === '' || x == null ? '-' : x; };
  return [
    o.store, o.name, o.date, o.dt, o.total, o.currency, o.base, o.cancelled ? YES : NO, o.pay, o.channel,
    o.isNew, o.custOrders, o.custSpent, l.group, f.group, o.ready ? YES : NO, o.days,
    dash(f.source), dash(f.type), dash(f.ref), dash(f.utmSource), dash(f.utmMedium), dash(f.utmCampaign), dash(f.landing),
    dash(l.source), dash(l.type), dash(l.ref), dash(l.utmSource), dash(l.utmMedium), dash(l.utmCampaign), dash(l.landing),
    /[?&]gclid=/.test(l.landing + ' ' + f.landing) ? YES : NO, /[?&]fbclid=/.test(l.landing + ' ' + f.landing) ? YES : NO,
    o.weekday, o.hour
  ];
}

function refreshOrders_() {
  var ss = SpreadsheetApp.getActive();
  var tz = ss.getSpreadsheetTimeZone();
  var p = getPeriod_();
  var stores = getStores_();
  var all = [], errors = [];
  stores.forEach(function (s) {
    try {
      var r = fetchOrders_(s, p, tz);
      all = all.concat(r.orders);
      setStoreStatus_(s, (r.partial ? 'ناقص (الوقت خلص، قلّل الفترة) - ' : 'OK - ') + r.orders.length + ' طلب');
      if (r.partial) errors.push(s.name + ' (ناقص)');
    } catch (e) {
      setStoreStatus_(s, 'خطأ: ' + e.message);
      errors.push(s.name);
    }
  });
  var sh = writeTable_(ss, SH.orders, [ORDER_COLS.map(first_)].concat(all.map(orderRow_)), ORDER_COLS, SHEET_DOCS[SH.orders]);
  if (all.length) {
    sh.getRange(HDR + 1, 3, all.length, 1).setNumberFormat('yyyy-mm-dd');
    sh.getRange(HDR + 1, 5, all.length, 1).setNumberFormat(MONEY_FMT);
    sh.getRange(HDR + 1, 7, all.length, 1).setNumberFormat(MONEY_FMT);
  }
  return { stores: stores, errors: errors, period: p, base: p.base, orders: all };
}

// ======================================================================
// التحليلات المحسوبة من الطلبات
// ======================================================================
function newAgg_() { return { n: 0, sales: 0, isNew: 0, daysSum: 0, daysN: 0, fn: 0, fsales: 0 }; }
function addLast_(a, o) {
  a.n++; a.sales += o.base; if (o.isNew === YES) a.isNew++;
  if (o.days !== '') { a.daysSum += Number(o.days); a.daysN++; }
}
function addFirst_(a, o) { a.fn++; a.fsales += o.base; }

function aggRow_(a, storeTotal) {
  return [a.n, round3_(a.sales), a.n ? round3_(a.sales / a.n) : 0, a.n ? a.isNew / a.n : 0,
    storeTotal ? a.sales / storeTotal : 0, a.fn, round3_(a.fsales), a.daysN ? Math.round(a.daysSum / a.daysN * 10) / 10 : '-'];
}
var AGG_COLS = [
  ['طلبات (آخر لمسة)', 'عدد الطلبات اللي الزبون فيها جه من هنا في آخر زيارة قبل الشراء.'],
  ['مبيعات (آخر لمسة)', 'مبيعات الطلبات دي بالعملة الموحدة.'],
  ['متوسط الطلب', 'المبيعات ÷ الطلبات: الزبون بيدفع كام في المرة.'],
  ['% زباين جداد', 'كام % من الطلبات دي لناس بتشتري لأول مرة.'],
  ['% من مبيعات المتجر', 'نصيب ده من كل مبيعات المتجر في الفترة.'],
  ['طلبات (أول لمسة)', 'عدد الطلبات اللي الزبون فيها عرفك من هنا أول مرة (حتى لو اشترى بعدين من مكان تاني).'],
  ['مبيعات (أول لمسة)', 'مبيعات الطلبات دي بالعملة الموحدة.'],
  ['متوسط الأيام لحد الشراء', 'الزبون بياخد كام يوم في المتوسط من أول زيارة لحد ما يشتري.']
];

function buildCampaigns_(ss, info) {
  var groups = {}, storeTotals = {};
  var key = function (store, v) {
    var src = v.utmSource || '', camp = v.utmCampaign || '';
    return (src || camp) ? [store, src || '-', camp || '-'] : [store, 'بدون حملة', '-'];
  };
  var get = function (k) { var id = k.join('\u0001'); return groups[id] || (groups[id] = { k: k, a: newAgg_() }); };
  info.orders.forEach(function (o) {
    if (o.cancelled) return;
    storeTotals[o.store] = (storeTotals[o.store] || 0) + o.base;
    addLast_(get(key(o.store, o.last)).a, o);
    addFirst_(get(key(o.store, o.first)).a, o);
  });
  var list = Object.keys(groups).map(function (id) { return groups[id]; });
  list.sort(function (x, y) { return x.k[0] < y.k[0] ? -1 : x.k[0] > y.k[0] ? 1 : (y.a.sales + y.a.fsales) - (x.a.sales + x.a.fsales); });
  var cols = [['المتجر', 'اسم المتجر.'], ['مصدر الحملة', 'utm_source في اللينك (مثلاً facebook أو اسم الحملة لو اتكتب هنا). «بدون حملة» = اللينك مكانش فيه UTM.'],
    ['اسم الحملة', 'utm_campaign في اللينك. أرقام طويلة زي 120252... = رقم حملة فيسبوك/إنستجرام في مدير الإعلانات.']].concat(AGG_COLS);
  var rows = [cols.map(first_)].concat(list.map(function (g) { return g.k.concat(aggRow_(g.a, storeTotals[g.k[0]])); }));
  var sh = writeTable_(ss, SH.campaigns, rows, cols, SHEET_DOCS[SH.campaigns]);
  fmtAgg_(sh, list.length, 4);
  var multi = info.stores.length > 1;
  var top = list.filter(function (g) { return g.k[1] !== 'بدون حملة' && g.a.sales > 0; })
    .sort(function (x, y) { return y.a.sales - x.a.sales; }).slice(0, 10)
    .map(function (g) { return [(multi ? g.k[0] + ': ' : '') + (g.k[2] !== '-' ? g.k[2] : g.k[1]), round3_(g.a.sales)]; });
  if (top.length) sideChart_(sh, cols.length + 2, 'أكتر 10 حملات جابت فلوس (آخر لمسة)', [['الحملة', 'المبيعات']].concat(top),
    Charts.ChartType.BAR, { legend: { position: 'none' } });
}

function buildSources_(ss, info) {
  var groups = {}, storeTotals = {}, ALL = 'كل المتاجر';
  var get = function (store, ch) { var id = store + '\u0001' + ch; return groups[id] || (groups[id] = { k: [store, ch], a: newAgg_() }); };
  var multi = info.stores.length > 1;
  info.orders.forEach(function (o) {
    if (o.cancelled) return;
    [o.store].concat(multi ? [ALL] : []).forEach(function (st) {
      storeTotals[st] = (storeTotals[st] || 0) + o.base;
      addLast_(get(st, o.last.group).a, o);
      addFirst_(get(st, o.first.group).a, o);
    });
  });
  var storeOrder = info.stores.map(function (s) { return s.name; }).concat(multi ? [ALL] : []);
  var list = [];
  storeOrder.forEach(function (st) {
    CHANNELS.forEach(function (ch) { var g = groups[st + '\u0001' + ch]; if (g) list.push(g); });
  });
  var cols = [['المتجر', 'اسم المتجر، و«كل المتاجر» = مجموعهم.'], ['المصدر', 'نوع المصدر: إعلانات مدفوعة، سوشيال، ChatGPT، بحث جوجل، واتساب، مباشر، حملات UTM تانية (لينكات فيها UTM مش معروف مصدرها)، مواقع تانية، غير معروف.']].concat(AGG_COLS);
  var rows = [cols.map(first_)].concat(list.map(function (g) { return g.k.concat(aggRow_(g.a, storeTotals[g.k[0]])); }));
  var sh = writeTable_(ss, SH.sources, rows, cols, SHEET_DOCS[SH.sources]);
  fmtAgg_(sh, list.length, 3);
  list.forEach(function (g, i) { if (g.k[0] === ALL) sh.getRange(HDR + 1 + i, 1, 1, cols.length).setBackground(TOTAL_BG); });
  var focus = multi ? ALL : storeOrder[0];
  var side = list.filter(function (g) { return g.k[0] === focus; })
    .map(function (g) { return [g.k[1], round3_(g.a.sales), round3_(g.a.fsales)]; });
  if (side.length) sideChart_(sh, cols.length + 2, 'المبيعات حسب المصدر: آخر لمسة وأول لمسة (' + focus + ')',
    [['المصدر', 'آخر لمسة (اشترى منه)', 'أول لمسة (عرفك منه)']].concat(side), Charts.ChartType.BAR);
}

/** جدول صغير جنب البيانات + رسم بياني تحته. */
function sideChart_(sh, col, title, values, type, extra) {
  sh.getRange(HDR - 1, col).setValue(title).setFontWeight('bold').setFontColor('#2d1b3d');
  sh.getRange(HDR, col, values.length, values[0].length).setValues(values);
  sh.getRange(HDR, col, 1, values[0].length).setFontWeight('bold').setBackground(HEADER_BG).setFontColor(HEADER_FG);
  sh.getRange(HDR + 1, col + 1, values.length - 1, values[0].length - 1).setNumberFormat(MONEY_FMT);
  chart_(sh, type, [sh.getRange(HDR, col, values.length, values[0].length)], HDR + values.length + 2, col, title, 620, 360, extra);
}

function fmtAgg_(sh, n, c0) {
  if (!n) return;
  var r = HDR + 1;
  sh.getRange(r, c0 + 1, n, 2).setNumberFormat(MONEY_FMT);
  sh.getRange(r, c0 + 3, n, 2).setNumberFormat(PCT_FMT);
  sh.getRange(r, c0 + 6, n, 1).setNumberFormat(MONEY_FMT);
}

/** أوقات الشراء: معادلات على شيت الطلبات. */
function buildTimes_(ss, info) {
  var sh = prepSheet_(ss, SH.times, 10);
  var O = q_(SH.orders);
  var names = info.stores.map(function (s) { return s.name; });
  var cols = [['اليوم', 'يوم الأسبوع.'], ['الطلبات', 'عدد الطلبات (كل المتاجر، من غير الملغي).'],
    ['المبيعات', 'المبيعات بالعملة الموحدة.'], ['متوسط الطلب', 'المبيعات ÷ الطلبات.'], ['% من الطلبات', 'نصيب اليوم ده من كل الطلبات.']]
    .concat(names.map(function (n) { return ['طلبات ' + n, 'عدد طلبات متجر ' + n + '.']; }));
  var r = HDR;
  sh.getRange(r - 1, 1).setValue('أيام الأسبوع').setFontWeight('bold').setFontSize(12);
  header_(sh, r, cols);
  var first = r + 1, last = r + WEEK_ORDER.length;
  var rows = WEEK_ORDER.map(function (d, i) {
    var x = first + i, cnd = O + '$' + OC.weekday + ':$' + OC.weekday + ',$A' + x + ',' + O + '$' + OC.cancelled + ':$' + OC.cancelled + ',"' + NO + '"';
    return [d, '=COUNTIFS(' + cnd + ')', '=SUMIFS(' + O + '$' + OC.totalBase + ':$' + OC.totalBase + ',' + cnd + ')',
      '=IFERROR(C' + x + '/B' + x + ',0)', '=IFERROR(B' + x + '/SUM($B$' + first + ':$B$' + last + '),0)']
      .concat(names.map(function (n) { return '=COUNTIFS(' + cnd + ',' + O + '$A:$A,"' + esc_(n) + '")'; }));
  });
  sh.getRange(first, 1, rows.length, cols.length).setValues(rows);
  sh.getRange(first, 3, rows.length, 2).setNumberFormat(MONEY_FMT);
  sh.getRange(first, 5, rows.length, 1).setNumberFormat(PCT_FMT);
  heat_(sh.getRange(first, 2, rows.length, 1));

  r = last + 3;
  sh.getRange(r - 1, 1).setValue('ساعات اليوم').setFontWeight('bold').setFontSize(12);
  var hcols = [['الساعة', 'الساعة (من 0 لـ 23). مثلاً 21 = من 9 لـ 10 بالليل.'], ['الوقت', 'نفس الساعة بالكلام.']].concat(cols.slice(1));
  header_(sh, r, hcols);
  var hf = r + 1, hl = r + 24;
  var hrows = [];
  for (var h = 0; h < 24; h++) {
    var x = hf + h, cnd = O + '$' + OC.hour + ':$' + OC.hour + ',$A' + x + ',' + O + '$' + OC.cancelled + ':$' + OC.cancelled + ',"' + NO + '"';
    hrows.push([h, hourLabel_(h), '=COUNTIFS(' + cnd + ')', '=SUMIFS(' + O + '$' + OC.totalBase + ':$' + OC.totalBase + ',' + cnd + ')',
      '=IFERROR(D' + x + '/C' + x + ',0)', '=IFERROR(C' + x + '/SUM($C$' + hf + ':$C$' + hl + '),0)']
      .concat(names.map(function (n) { return '=COUNTIFS(' + cnd + ',' + O + '$A:$A,"' + esc_(n) + '")'; })));
  }
  sh.getRange(hf, 1, 24, hcols.length).setValues(hrows);
  sh.getRange(hf, 4, 24, 2).setNumberFormat(MONEY_FMT);
  sh.getRange(hf, 6, 24, 1).setNumberFormat(PCT_FMT);
  heat_(sh.getRange(hf, 3, 24, 1));
  sh.setColumnWidths(1, hcols.length, 110);
  var cc = hcols.length + 2;
  chart_(sh, Charts.ChartType.COLUMN, [sh.getRange(first - 1, 1, WEEK_ORDER.length + 1, 2)], HDR, cc,
    'الطلبات حسب يوم الأسبوع', 560, 300, { legend: { position: 'none' } });
  chart_(sh, Charts.ChartType.COLUMN, [sh.getRange(hf - 1, 2, 25, 2)], r, cc,
    'الطلبات حسب الساعة', 760, 320, { legend: { position: 'none' } });
}

function hourLabel_(h) {
  var to = (h + 1) % 24;
  var f = function (x) { var p = x < 12 ? 'ص' : 'م'; var y = x % 12; if (y === 0) y = 12; return y + ' ' + p; };
  return 'من ' + f(h) + ' لـ ' + f(to);
}

function heat_(range) {
  var sh = range.getSheet();
  var rules = sh.getConditionalFormatRules();
  rules.push(SpreadsheetApp.newConditionalFormatRule().setGradientMinpoint('#ffffff').setGradientMaxpoint('#57bb8a')
    .setRanges([range]).build());
  sh.setConditionalFormatRules(rules);
}

// ======================================================================
// المبيعات اليومية + الملخص
// ======================================================================
function buildDaily_(ss, info) {
  var sh = prepSheet_(ss, SH.daily, 8);
  var O = q_(SH.orders);
  var p = info.period;
  var names = info.stores.map(function (s) { return s.name; });
  var cols = [['التاريخ', 'اليوم.']].concat(names.map(function (n) {
    return [n, 'مبيعات متجر ' + n + ' في اليوم ده بالعملة الموحدة (' + info.base + ')، من غير الملغي.'];
  })).concat([['الإجمالي', 'مجموع كل المتاجر في اليوم ده.']]);
  header_(sh, HDR, cols);
  var rows = [];
  for (var d = p.from; d <= p.to; d++) {
    var r = HDR + 1 + rows.length;
    var row = [d];
    names.forEach(function (n, k) {
      var col = colLetter_(k + 2);
      row.push('=SUMIFS(' + O + '$' + OC.totalBase + ':$' + OC.totalBase + ',' + O + '$A:$A,' + col + '$' + HDR + ',' +
        O + '$' + OC.date + ':$' + OC.date + ',$A' + r + ',' + O + '$' + OC.cancelled + ':$' + OC.cancelled + ',"' + NO + '")');
    });
    row.push('=SUM(B' + r + ':' + colLetter_(names.length + 1) + r + ')');
    rows.push(row);
  }
  sh.getRange(HDR + 1, 1, rows.length, cols.length).setValues(rows);
  sh.getRange(HDR + 1, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(HDR + 1, 2, rows.length, cols.length - 1).setNumberFormat(MONEY_FMT);
  return { sheet: sh, rows: rows.length, cols: cols.length };
}

/** إجماليات الفترة من تحليلات شوبيفاي: مبيعات + طلبات + زيارات + نسبة شراء. */
function periodTotals_(s, a, b) {
  var one = function (q) {
    var res = gql_(s, SHOPIFYQL_GQL, { q: q }).shopifyqlQuery;
    if (res.parseErrors && res.parseErrors.length) throw new Error(res.parseErrors.join(' | '));
    var cols = res.tableData.columns, row = (res.tableData.rows || [])[0], o = {};
    if (!row) return o;
    cols.forEach(function (c, j) { o[c.name] = Number(Array.isArray(row) ? row[j] : row[c.name]) || 0; });
    return o;
  };
  var range = ' SINCE ' + a + ' UNTIL ' + b;
  var sales = one('FROM sales SHOW total_sales, orders' + range);
  var sess = {};
  try { sess = one('FROM sessions SHOW sessions, conversion_rate' + range); } catch (e) { sess = { err: e.message }; }
  return { sales: (sales.total_sales || 0) * s.rate, orders: sales.orders || 0, sessions: sess.sessions || 0, conv: sess.conversion_rate || 0 };
}

function buildDashboard_(ss, info, daily) {
  var sh = ss.getSheetByName(SH.dash) || ss.insertSheet(SH.dash);
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  sh.setConditionalFormatRules([]);
  sh.clear();
  clearNotes_(sh);
  sh.setRightToLeft(true);
  docBlock_(sh, 1, 1, 12, SHEET_DOCS[SH.dash]);
  var O = q_(SH.orders), p = info.period;
  var names = info.stores.map(function (s) { return s.name; });
  var N = names.length, NOc = '"' + NO + '"', YESc = '"' + YES + '"';
  var col = function (c) { return O + '$' + c + ':$' + c; };

  sh.getRange(HDR, 1).setValue('الفترة: ' + p.label + '   |   آخر تحديث: ' + now_() + '   |   العملة الموحدة: ' + info.base +
    (info.errors.length ? '   |   ⚠ مشكلة في: ' + info.errors.join('، ') + ' (بص على الإعدادات)' : '')).setFontWeight('bold').setFontColor('#444444');
  var cardTop = HDR + 3;
  var r = cardTop + 9;

  // ---------- 1) ملخص كل متجر ----------
  section_(sh, r++, '1) ملخص كل متجر في الفترة دي', 'كل الأرقام هنا معادلات على شيت «الطلبات»، والطلبات الملغية مش محسوبة.');
  var kpi = [
    ['المتجر', 'اسم المتجر.'], ['عدد الطلبات', 'عدد الطلبات غير الملغية.'],
    ['المبيعات (' + info.base + ')', 'مجموع الطلبات بالعملة الموحدة.'],
    ['متوسط الطلب', 'المبيعات ÷ الطلبات: الزبون بيدفع كام في المرة. لو بيقل، اعمل عروض باندل أو شحن مجاني فوق مبلغ معين.'],
    ['زباين جداد', 'طلبات من ناس بتشتري لأول مرة.'], ['زباين راجعين', 'طلبات من ناس اشتروا قبل كده.'],
    ['% زباين جداد', 'جداد ÷ (جداد + راجعين). عالي جداً = بتجيب ناس جديدة بس مش بيرجعوا.'],
    ['% من الإجمالي', 'نصيب المتجر من مبيعات كل المتاجر.'], ['طلبات ملغية', 'عدد الطلبات اللي اتلغت (مش داخلة في الباقي).']
  ];
  header_(sh, r, kpi);
  var f1 = r + 1, tot = f1 + N;
  var rows = names.map(function (n, i) {
    var x = f1 + i, cond = col(OC.store) + ',$A' + x + ',' + col(OC.cancelled) + ',' + NOc;
    return [n, '=COUNTIFS(' + cond + ')', '=SUMIFS(' + col(OC.totalBase) + ',' + cond + ')', '=IFERROR(C' + x + '/B' + x + ',0)',
      '=COUNTIFS(' + cond + ',' + col(OC.isNew) + ',' + YESc + ')', '=COUNTIFS(' + cond + ',' + col(OC.isNew) + ',' + NOc + ')',
      '=IFERROR(E' + x + '/(E' + x + '+F' + x + '),0)', '=IFERROR(C' + x + '/$C$' + tot + ',0)',
      '=COUNTIFS(' + col(OC.store) + ',$A' + x + ',' + col(OC.cancelled) + ',' + YESc + ')'];
  });
  var L = tot - 1, sum = function (c) { return '=SUM(' + c + f1 + ':' + c + L + ')'; };
  rows.push(['الإجمالي', sum('B'), sum('C'), '=IFERROR(C' + tot + '/B' + tot + ',0)', sum('E'), sum('F'),
    '=IFERROR(E' + tot + '/(E' + tot + '+F' + tot + '),0)', 1, sum('I')]);
  sh.getRange(f1, 1, rows.length, kpi.length).setValues(rows);
  sh.getRange(tot, 1, 1, kpi.length).setFontWeight('bold').setBackground(TOTAL_BG);
  sh.getRange(f1, 3, rows.length, 2).setNumberFormat(MONEY_FMT);
  sh.getRange(f1, 7, rows.length, 2).setNumberFormat(PCT_FMT);
  r = tot + 3;

  // ---------- 2) مقارنة بالفترة اللي قبلها ----------
  section_(sh, r++, '2) مقارنة بالفترة اللي قبلها (' + p.prevFromStr + ' ← ' + p.prevToStr + ')',
    'الأرقام دي من تحليلات شوبيفاي نفسه، وبتقارن الفترة اللي اخترتها بنفس عدد الأيام اللي قبلها على طول. «التغيير» الأخضر = أحسن، والأحمر = أقل.');
  var cmp = [['المتجر', 'اسم المتجر.'],
    ['المبيعات (دلوقتي)', 'إجمالي المبيعات في الفترة اللي اخترتها (من شوبيفاي، بالعملة الموحدة، والمرتجعات مخصومة).'],
    ['المبيعات (قبلها)', 'نفس الرقم في الفترة اللي قبلها.'], ['التغيير', 'زادت ولا قلت بكام %.'],
    ['الطلبات (دلوقتي)', 'عدد الطلبات.'], ['الطلبات (قبلها)', 'عدد الطلبات في الفترة اللي قبلها.'], ['التغيير', 'زادت ولا قلت بكام %.'],
    ['الزيارات (دلوقتي)', 'كام مرة الناس دخلوا الموقع.'], ['الزيارات (قبلها)', 'نفس الرقم في الفترة اللي قبلها.'], ['التغيير', 'زادت ولا قلت بكام %.'],
    ['نسبة الشراء (دلوقتي)', 'من كل 100 زيارة كام واحد اشترى. مثلاً 1.5% = 1.5 من كل 100.'], ['نسبة الشراء (قبلها)', 'نفس الرقم في الفترة اللي قبلها.']];
  header_(sh, r, cmp);
  var c1 = r + 1, cRows = [], acc = { s: 0, ps: 0, o: 0, po: 0, v: 0, pv: 0, cv: 0, pcv: 0 };
  info.stores.forEach(function (s, i) {
    var x = c1 + i;
    try {
      if (timeLeft_() < 45000) throw new Error('الوقت خلص');
      var a = periodTotals_(s, p.fromStr, p.toStr), b = periodTotals_(s, p.prevFromStr, p.prevToStr);
      acc.s += a.sales; acc.ps += b.sales; acc.o += a.orders; acc.po += b.orders; acc.v += a.sessions; acc.pv += b.sessions;
      acc.cv += a.conv * a.sessions; acc.pcv += b.conv * b.sessions;
      cRows.push([s.name, round3_(a.sales), round3_(b.sales), chg_('B', 'C', x), a.orders, b.orders, chg_('E', 'F', x),
        a.sessions, b.sessions, chg_('H', 'I', x), a.conv, b.conv]);
    } catch (e) {
      cRows.push([s.name, 'مقدرتش أجيب الأرقام: ' + e.message.slice(0, 120), '', '', '', '', '', '', '', '', '', '']);
    }
  });
  var ct = c1 + cRows.length;
  cRows.push(['الإجمالي', round3_(acc.s), round3_(acc.ps), chg_('B', 'C', ct), acc.o, acc.po, chg_('E', 'F', ct), acc.v, acc.pv, chg_('H', 'I', ct),
    acc.v ? acc.cv / acc.v : 0, acc.pv ? acc.pcv / acc.pv : 0]);
  sh.getRange(c1, 1, cRows.length, cmp.length).setValues(cRows);
  sh.getRange(ct, 1, 1, cmp.length).setFontWeight('bold').setBackground(TOTAL_BG);
  sh.getRange(c1, 2, cRows.length, 2).setNumberFormat(MONEY_FMT);
  [4, 7, 10].forEach(function (c) { sh.getRange(c1, c, cRows.length, 1).setNumberFormat(CHANGE_FMT).setFontWeight('bold'); });
  sh.getRange(c1, 11, cRows.length, 2).setNumberFormat('0.00%');
  r = ct + 3;
  section_(sh, cardTop - 1, 'نظرة سريعة', 'كارت لكل متجر: المبيعات والطلبات ومتوسط الطلب، والتغيير عن الفترة اللي قبلها (أخضر = أحسن، أحمر = أقل).');
  buildCards_(sh, info, cardTop, f1, tot, c1, ct);

  // ---------- 3) الزباين جايين منين ----------
  section_(sh, r++, '3) الزباين جايين منين؟ (آخر زيارة قبل الشراء)', 'تفاصيل أكتر (أول لمسة وآخر لمسة ومتوسط الطلب) في شيت «المصادر»، وكل حملة لوحدها في شيت «الحملات».');
  var ch = [['المصدر', 'نوع المصدر.']].concat(names.map(function (n) { return ['طلبات ' + n, 'عدد طلبات متجر ' + n + ' من المصدر ده.']; }))
    .concat([['طلبات الكل', 'كل المتاجر.'], ['مبيعات الكل (' + info.base + ')', 'مبيعات المصدر ده في كل المتاجر.'], ['% من المبيعات', 'نصيب المصدر ده من كل المبيعات.']]);
  header_(sh, r, ch);
  var h1 = r + 1, ht = h1 + CHANNELS.length;
  var chRows = CHANNELS.map(function (c, i) {
    var x = h1 + i, cnd = col(OC.chLast) + ',$A' + x + ',' + col(OC.cancelled) + ',' + NOc;
    return [c].concat(names.map(function (n) { return '=COUNTIFS(' + cnd + ',' + col(OC.store) + ',"' + esc_(n) + '")'; }))
      .concat(['=COUNTIFS(' + cnd + ')', '=SUMIFS(' + col(OC.totalBase) + ',' + cnd + ')',
        '=IFERROR(' + colLetter_(N + 3) + x + '/' + colLetter_(N + 3) + '$' + ht + ',0)']);
  });
  var t = ['الإجمالي'];
  for (var k = 2; k <= N + 3; k++) t.push('=SUM(' + colLetter_(k) + h1 + ':' + colLetter_(k) + (ht - 1) + ')');
  t.push(1);
  chRows.push(t);
  sh.getRange(h1, 1, chRows.length, ch.length).setValues(chRows);
  sh.getRange(ht, 1, 1, ch.length).setFontWeight('bold').setBackground(TOTAL_BG);
  sh.getRange(h1, N + 3, chRows.length, 1).setNumberFormat(MONEY_FMT);
  sh.getRange(h1, N + 4, chRows.length, 1).setNumberFormat(PCT_FMT);
  heat_(sh.getRange(h1, N + 4, CHANNELS.length, 1));
  r = ht + 3;

  // ---------- 4) الرسومات ----------
  section_(sh, r++, '4) رسومات: المبيعات كل يوم، وجاية منين، ونصيب كل متجر', 'الخط = المبيعات كل يوم (من شيت «المبيعات اليومية»). الأعمدة = مبيعات كل مصدر. الدايرة = نصيب كل متجر.');
  chart_(sh, Charts.ChartType.LINE, [daily.sheet.getRange(HDR, 1, daily.rows + 1, daily.cols)], r, 1,
    'المبيعات كل يوم (' + info.base + ')', 1000, 340, { curveType: 'function' });
  var cr = r + 18;
  chart_(sh, Charts.ChartType.BAR, [sh.getRange(h1 - 1, 1, CHANNELS.length + 1, 1), sh.getRange(h1 - 1, N + 3, CHANNELS.length + 1, 1)],
    cr, 1, 'المبيعات حسب المصدر (' + info.base + ')', 560, 340, { legend: { position: 'none' } });
  if (N > 1) {
    chart_(sh, Charts.ChartType.PIE, [sh.getRange(f1 - 1, 1, N + 1, 1), sh.getRange(f1 - 1, 3, N + 1, 1)],
      cr, 6, 'نصيب كل متجر من المبيعات', 430, 340, { pieHole: 0.45 });
  }

  sh.setColumnWidth(1, 190);
  sh.setColumnWidths(2, Math.max(kpi.length, cmp.length, ch.length) - 1, 115);
}

/** كروت المتاجر فوق الملخص: لوجو + أهم 5 أرقام لكل متجر، وعمود للإجمالي. */
function buildCards_(sh, info, top, f1, tot, c1, ct) {
  var N = info.stores.length;
  var labels = ['', 'المتجر', 'المبيعات (' + info.base + ')', 'الطلبات', 'متوسط الطلب', 'التغيير عن الفترة اللي قبلها', '% زباين جداد'];
  var grid = labels.map(function (l) { return [l]; });
  var add = function (logo, name, kr, cr) {
    var v = [logo ? '=IMAGE("' + esc_(logo) + '",1)' : '', name, '=C' + kr, '=B' + kr, '=D' + kr, '=IFERROR(D' + cr + '*1,"—")', '=G' + kr];
    v.forEach(function (x, i) { grid[i].push(x); });
  };
  info.stores.forEach(function (s, i) { add(s.logo || defaultLogo_(s.shop), s.name, f1 + i, c1 + i); });
  if (N > 1) add('', 'كل المتاجر', tot, ct);
  var w = grid[0].length;
  var rg = sh.getRange(top, 1, labels.length, w);
  rg.setValues(grid).setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#d9d2e3', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(top, 1, labels.length, 1).setFontWeight('bold').setFontColor('#2d1b3d').setBackground('#f6f3f9');
  sh.setRowHeight(top, 95);
  sh.getRange(top + 1, 2, 1, w - 1).setFontWeight('bold').setFontSize(13).setBackground(HEADER_BG).setFontColor(HEADER_FG);
  sh.getRange(top + 2, 2, 1, w - 1).setFontWeight('bold').setFontSize(16).setFontColor('#2d1b3d').setNumberFormat(MONEY_FMT);
  sh.getRange(top + 3, 2, 1, w - 1).setFontSize(13).setNumberFormat('#,##0');
  sh.getRange(top + 4, 2, 1, w - 1).setFontSize(13).setNumberFormat(MONEY_FMT);
  sh.getRange(top + 5, 2, 1, w - 1).setFontSize(13).setFontWeight('bold').setNumberFormat(CHANGE_FMT);
  sh.getRange(top + 6, 2, 1, w - 1).setFontSize(13).setNumberFormat(PCT_FMT);
  if (N > 1) sh.getRange(top + 1, w, labels.length - 1, 1).setBackground(TOTAL_BG).setFontColor('#2d1b3d');
}

// لوجو ووركسبيس افتراضي لكل متجر معروف (لو خانته في الإعدادات فاضية)
var STORE_DEFAULTS = {
  'alnuwair-ibr7pnrb': { logo: 'https://i.ibb.co/zD4xjyB/Golden-daisies-on-aubergine-silk.png', keys: ['nower', 'nowair', 'nuwair', 'نوير'] },
  'rqh5ak-1s': { logo: 'https://i.ibb.co/fG8dt01M/Massilah-Turquoise-wadi-emblem.png', keys: ['massilah', 'massila', 'masila', 'مسيلة'] },
  'rqk60j-ri': { logo: 'https://i.ibb.co/nskVQDvT/Sultan.png', keys: ['sultan', 'سلطان'] }
};
function shopKey_(shop) { return String(shop || '').replace(/\.myshopify\.com$/, ''); }
function defaultLogo_(shop) { var d = STORE_DEFAULTS[shopKey_(shop)]; return d ? d.logo : ''; }

function chg_(a, b, x) { return '=IFERROR(' + a + x + '/' + b + x + '-1,"")'; }

function section_(sh, row, title, note) {
  sh.getRange(row, 1).setValue(title).setFontWeight('bold').setFontSize(12).setNote(note);
}

// ======================================================================
// التقارير الجاهزة (ShopifyQL)
// ======================================================================
var SHOPIFYQL_GQL =
  'query($q: String!) { shopifyqlQuery(query: $q) { tableData { columns { name dataType displayName } rows } parseErrors } }';

function refreshQueries() {
  var ss = SpreadsheetApp.getActive();
  var qs = ss.getSheetByName(SH.queries);
  if (!qs || qs.getLastRow() < 2) return;
  var stores = getStores_();
  var p = getPeriod_();
  var rows = qs.getRange(2, 1, qs.getLastRow() - 1, 7).getValues();
  rows.forEach(function (r, i) {
    var tab = String(r[0] || '').trim(), q = String(r[1] || '').trim();
    var run = r[2] === true || String(r[2]).toUpperCase() === 'TRUE';
    var which = String(r[3] || 'الكل').trim();
    var statusCell = qs.getRange(i + 2, 5);
    if (!tab || !q || !run) return;
    if (timeLeft_() < 30000) { statusCell.setValue('متشغلش (الوقت خلص): اختار «تحديث التقارير الجاهزة بس»'); return; }
    q = q.split(REPORT_PLACEHOLDER).join('SINCE ' + p.fromStr + ' UNTIL ' + p.toStr);
    var targets = (which === 'الكل' || which.toLowerCase() === 'all' || !which) ? stores : stores.filter(function (s) { return s.name === which; });
    if (!targets.length) { statusCell.setValue('خطأ: مفيش متجر مفعّل اسمه «' + which + '»'); return; }

    var headers = ['store'], titles = { store: 'المتجر' }, pct = {}, data = [], errs = [];
    targets.forEach(function (s) {
      try {
        checkStore_(s);
        var res = gql_(s, SHOPIFYQL_GQL, { q: q }).shopifyqlQuery;
        if (res.parseErrors && res.parseErrors.length) throw new Error('خطأ في الاستعلام: ' + res.parseErrors.join(' | '));
        var cols = res.tableData.columns;
        cols.forEach(function (c) {
          if (headers.indexOf(c.name) < 0) { headers.push(c.name); titles[c.name] = COL_AR[c.name] || c.displayName || c.name; }
          if (/_rate$/.test(c.name) || /PERCENT/i.test(String(c.dataType))) pct[c.name] = true;
        });
        (res.tableData.rows || []).forEach(function (row) {
          var o = { store: s.name };
          cols.forEach(function (c, j) {
            var val = Array.isArray(row) ? row[j] : row[c.name];
            o[c.name] = toCell_(val, c.dataType, c.name);
          });
          data.push(o);
        });
      } catch (e) { errs.push(s.name + ': ' + e.message); }
    });
    var out = [headers.map(function (h) { return titles[h]; })].concat(data.map(function (o) {
      return headers.map(function (h) { return o[h] === undefined || o[h] === '' ? '—' : o[h]; });
    }));
    var doc = [tab, String(r[5] || '') || 'تقرير من تحليلات شوبيفاي.', String(r[6] || '') || '-'];
    if (data.length || !errs.length) {
      var sh = writeTable_(ss, tab, out, headers.map(function (h) { return [titles[h], h]; }), doc);
      headers.forEach(function (h, j) { if (pct[h] && data.length) sh.getRange(HDR + 1, j + 1, data.length, 1).setNumberFormat('0.00%'); });
      sh.getRange(HDR + 1, 1, Math.max(data.length, 1), headers.length).setHorizontalAlignment('center');
    }
    statusCell.setValue((errs.length ? 'خطأ: ' + errs.join(' || ') + ' | ' : 'OK - ') + data.length + ' صف - ' + now_());
  });
}

function toCell_(val, type, name) {
  if (val === null || val === undefined || val === '') return VALUE_AR_COLS.indexOf(name) >= 0 || /_name$|_source$|_path$|_title$|country|campaign|channel/.test(name) ? UNKNOWN : '';
  if (typeof val === 'object') return JSON.stringify(val);
  if (VALUE_AR_COLS.indexOf(name) >= 0 && VALUE_AR[String(val).toLowerCase()]) return VALUE_AR[String(val).toLowerCase()];
  var t = String(type || '').toUpperCase();
  if (/MONEY|NUMBER|INTEGER|FLOAT|PERCENT|DECIMAL|DURATION/.test(t) && !isNaN(Number(val))) return Number(val);
  return val;
}

// ======================================================================
// حملات الواتساب (ربط شيت Respond بمبيعات الموقع)
// ======================================================================
var WA_COLS = [
  ['المتجر', 'المتجر اللي الحملة اتبعتت منه (من اسم الووركسبيس في Respond).'],
  ['الحملة', 'اسم الحملة في Respond. لازم يكون هو نفسه utm_campaign في لينك الموقع عشان نعرف مين اشترى منها.'],
  ['التاريخ', 'يوم إرسال الحملة (بتوقيت الكويت).'],
  ['اتبعتت لـ', 'عدد الأرقام اللي الحملة اتبعتت لها.'],
  ['وصلت', 'عدد الرسايل اللي وصلت فعلاً.'],
  ['اتقرت', 'عدد الرسايل اللي اتفتحت واتقرت.'],
  ['% اتقرت', 'اتقرت ÷ وصلت. مثلاً 60% = 6 من كل 10 وصلتلهم قروها.'],
  ['التكلفة', 'وصلت × سعر الرسالة (من إعدادات شيت Respond) محوّل للدينار.'],
  ['طلبات الموقع', 'طلبات الموقع اللي الزبون فيها دخل من لينك الحملة دي في آخر زيارة قبل الشراء.'],
  ['مبيعات الموقع', 'مبيعات الطلبات دي.'],
  ['طلبات عرفتنا منها', 'طلبات الزبون فيها عرفك أول مرة من الحملة دي (حتى لو اشترى بعدين من مكان تاني).'],
  ['مبيعات الصيدلية', 'مبيعات الفروع للناس اللي استلموا الحملة (من شيت Analyser في Respond). «—» = مش موجودة هناك.'],
  ['إجمالي المبيعات', 'مبيعات الموقع + مبيعات الصيدلية.'],
  ['العائد (ROAS)', 'إجمالي المبيعات ÷ التكلفة. فوق 1 = كسبانة، تحت 1 = خسرانة.']
];

function sheetIdFromUrl_(u) {
  var m = String(u || '').match(/\/d\/([a-zA-Z0-9_-]{20,})/);
  return m ? m[1] : (/^[a-zA-Z0-9_-]{20,}$/.test(String(u).trim()) ? String(u).trim() : '');
}
function num_(v) { if (typeof v === 'number') return v; var n = Number(String(v || '').replace(/[,%\s]/g, '')); return isNaN(n) ? 0 : n; }
function norm_(v) { return String(v || '').trim().toLowerCase(); }
/** بيرجع جدول من شيت تاني كـ objects، والعناوين بيتدور عليها في أول 10 صفوف. */
function readTable_(sh, mustHave) {
  if (!sh) return [];
  var data = sh.getDataRange().getValues();
  for (var h = 0; h < Math.min(10, data.length); h++) {
    if (data[h].map(String).indexOf(mustHave) >= 0) {
      var hdr = data[h].map(function (x) { return String(x).trim(); });
      return data.slice(h + 1).map(function (r) { var o = {}; hdr.forEach(function (k, j) { if (k) o[k] = r[j]; }); return o; });
    }
  }
  return [];
}
function storeForWorkspace_(ws, stores) {
  var w = norm_(ws);
  for (var i = 0; i < stores.length; i++) {
    var s = stores[i];
    if (s.workspace && norm_(s.workspace) === w) return s.name;
    var d = STORE_DEFAULTS[shopKey_(s.shop)];
    var keys = (d ? d.keys : []).concat([norm_(s.name)]);
    if (keys.some(function (k) { return k && w.indexOf(k) >= 0; })) return s.name;
  }
  return '';
}

function buildWhatsapp_(ss, info) {
  var g = getGlobals_(), id = sheetIdFromUrl_(g.respond);
  var cols = WA_COLS;
  if (!id) {
    writeTable_(ss, SH.whatsapp, [cols.map(first_)], cols, SHEET_DOCS[SH.whatsapp]);
    ss.getSheetByName(SH.whatsapp).getRange(HDR + 1, 1).setValue('حط لينك شيت Respond في «الإعدادات» (خانة «شيت Respond (رابط)») وبعدين اعمل تحديث.');
    return;
  }
  var rs;
  try { rs = SpreadsheetApp.openById(id); } catch (e) { throw new Error('مقدرتش أفتح شيت Respond. اتأكد إن الإيميل ده عنده صلاحية عليه.'); }
  var tz = ss.getSpreadsheetTimeZone(), p = info.period;
  // سعر الرسالة من إعدادات Respond
  var set = {};
  var sv = rs.getSheetByName('Settings') ? rs.getSheetByName('Settings').getDataRange().getValues() : [];
  sv.forEach(function (r) { set[String(r[0]).trim()] = r[1]; });
  var costPerMsg = num_(set['Message cost (USD)'] || 0.0792) * num_(set['KWD per 1 USD'] || 0.31272);
  // مبيعات الصيدلية من Analyser
  var pharm = {};
  readTable_(rs.getSheetByName('Analyser'), 'Campaign').forEach(function (r) {
    var k = norm_(r['Campaign']); if (!k) return;
    var x = pharm[k] || (pharm[k] = { sales: 0, cost: 0 });
    x.sales += num_(r['Sales (KWD)']); x.cost += num_(r['Cost (KWD)']);
  });
  // الطلبات حسب اسم الحملة
  var last = {}, first = {};
  info.orders.forEach(function (o) {
    if (o.cancelled) return;
    var add = function (map, v) {
      [v.utmCampaign, v.utmSource].map(norm_).filter(function (k, i, a) { return k && a.indexOf(k) === i; }).forEach(function (k) {
        var key = o.store + '\u0001' + k, x = map[key] || (map[key] = { n: 0, sales: 0 });
        x.n++; x.sales += o.base;
      });
    };
    add(last, o.last); add(first, o.first);
  });
  var names = info.stores.map(function (s) { return s.name; });
  var rows = [];
  readTable_(rs.getSheetByName('Broadcasts'), 'Name').forEach(function (b) {
    var name = String(b['Name'] || '').trim();
    if (!name) return;
    var t = b['Broadcast Time (Kuwait)'];
    var d = t instanceof Date ? dateSerial_(t, tz) : toSerial_(String(t).slice(0, 10), tz);
    if (!d || d < p.from || d > p.to) return;
    var store = storeForWorkspace_(b['Workspace'], info.stores);
    if (!store) return; // ووركسبيس لمتجر مش مفعّل
    var k = norm_(name), del = num_(b['Delivered']), read = num_(b['Read']);
    var L = last[store + '\u0001' + k] || { n: 0, sales: 0 }, F = first[store + '\u0001' + k] || { n: 0, sales: 0 };
    var ph = pharm[k];
    var cost = ph && ph.cost ? ph.cost : del * costPerMsg;
    var total = L.sales + (ph ? ph.sales : 0);
    rows.push([store, name, d, num_(b['Recipients']), del, read, del ? read / del : 0, round3_(cost),
      L.n, round3_(L.sales), F.n, ph ? round3_(ph.sales) : '—', round3_(total), cost ? Math.round(total / cost * 100) / 100 : 0]);
  });
  rows.sort(function (a, b) { return names.indexOf(a[0]) - names.indexOf(b[0]) || b[2] - a[2]; });
  var sh = writeTable_(ss, SH.whatsapp, [cols.map(first_)].concat(rows), cols, SHEET_DOCS[SH.whatsapp]);
  if (!rows.length) { sh.getRange(HDR + 1, 1).setValue('مفيش حملات واتساب في الفترة دي للمتاجر المفعّلة.'); return; }
  var n = rows.length, f = HDR + 1, tr = f + n;
  var S = function (c) { return '=SUM(' + c + f + ':' + c + (tr - 1) + ')'; };
  sh.getRange(tr, 1, 1, cols.length).setValues([['الإجمالي', n + ' حملة', '', S('D'), S('E'), S('F'), '=IFERROR(F' + tr + '/E' + tr + ',0)', S('H'),
    S('I'), S('J'), S('K'), S('L'), S('M'), '=IFERROR(M' + tr + '/H' + tr + ',0)']]).setFontWeight('bold').setBackground(TOTAL_BG);
  sh.getRange(f, 3, n, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(f, 4, n + 1, 3).setNumberFormat('#,##0');
  sh.getRange(f, 7, n + 1, 1).setNumberFormat(PCT_FMT);
  sh.getRange(f, 8, n + 1, 1).setNumberFormat(MONEY_FMT);
  sh.getRange(f, 10, n + 1, 1).setNumberFormat(MONEY_FMT);
  sh.getRange(f, 12, n + 1, 2).setNumberFormat(MONEY_FMT);
  var roas = sh.getRange(f, 14, n + 1, 1).setNumberFormat('0.00').setFontWeight('bold');
  var rules = sh.getConditionalFormatRules();
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(1).setFontColor('#c0392b').setBackground('#fde2e1').setRanges([roas]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(3).setFontColor('#1e7b4f').setBackground('#dff3e8').setRanges([roas]).build());
  sh.setConditionalFormatRules(rules);
  var top = rows.slice().sort(function (a, b) { return b[12] - a[12]; }).slice(0, 12)
    .map(function (r) { return [(names.length > 1 ? r[0] + ': ' : '') + r[1], r[7], r[9], r[11] === '—' ? 0 : r[11]]; });
  sideChart_(sh, cols.length + 2, 'أكتر 12 حملة جابت فلوس: التكلفة والمبيعات', [['الحملة', 'التكلفة', 'مبيعات الموقع', 'مبيعات الصيدلية']].concat(top),
    Charts.ChartType.BAR, { isStacked: false });
}

// ======================================================================
// التشغيل
// ======================================================================
function refreshOrdersAndAnalysis() {
  var ss = SpreadsheetApp.getActive();
  var info = refreshOrders_();
  buildCampaigns_(ss, info);
  buildSources_(ss, info);
  buildTimes_(ss, info);
  try { buildWhatsapp_(ss, info); } catch (e) { info.errors.push('حملات الواتساب: ' + e.message); }
  var daily = buildDaily_(ss, info);
  buildDashboard_(ss, info, daily);
  return info;
}

function refreshAll() {
  T0 = Date.now();
  try {
    var info = refreshOrdersAndAnalysis();
    refreshQueries();
    setStatus_(info.errors.length ? 'تم مع مشاكل في: ' + info.errors.join('، ') + ' (بص على عمود «آخر حالة»)' : 'OK');
  } catch (e) {
    setStatus_('خطأ: ' + e.message);
    throw e;
  }
}

function installDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'refreshAll') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('refreshAll').timeBased().everyDays(1).atHour(7).create();
  setStatus_('التحديث التلقائي شغال كل يوم الساعة 7 الصبح');
}

// ======================================================================
// الدليل
// ======================================================================
function buildGuide_(ss) {
  var sh = ss.getSheetByName(SH.guide) || ss.insertSheet(SH.guide);
  sh.clear();
  clearNotes_(sh);
  sh.setRightToLeft(true);
  docBlock_(sh, 1, 1, 3, SHEET_DOCS[SH.guide]);
  var rows = [['الشيت', 'الخانة / العمود', 'الشرح']];
  rows.push(['ابدأ هنا', '1', 'من قائمة Shopify اختار «1) تجهيز / ترقية الشيت» (مرة واحدة بعد ما تلصق الكود).']);
  rows.push(['ابدأ هنا', '2', 'في «الإعدادات» اكتب الفترة (من تاريخ / إلى تاريخ) وعلّم على المتاجر اللي عايزها.']);
  rows.push(['ابدأ هنا', '3', 'اختار «تحديث كل البيانات». بعدها ابدأ من شيت «الملخص».']);
  rows.push(['ابدأ هنا', '4', 'اختار «تفعيل التحديث التلقائي يومياً» عشان يتحدث لوحده كل يوم الصبح.']);
  var addSheet = function (name, doc) {
    rows.push([name, 'بيعرض إيه', doc[1]]);
    rows.push([name, 'تستفيد منه إزاي', doc[2]]);
  };
  [SH.dash, SH.settings, SH.campaigns, SH.whatsapp, SH.sources, SH.times, SH.daily, SH.orders, SH.queries].forEach(function (n) { addSheet(n, SHEET_DOCS[n]); });
  WA_COLS.forEach(function (c, i) { rows.push([SH.whatsapp, colLetter_(i + 1) + ': ' + c[0], c[1]]); });
  STORE_COLS.forEach(function (c, i) { rows.push([SH.settings, colLetter_(i + 1) + ': ' + c[0], c[1]]); });
  GLOBALS.forEach(function (g) { rows.push([SH.settings, g[1], g[3]]); });
  AGG_COLS.forEach(function (c) { rows.push([SH.campaigns + ' / ' + SH.sources, c[0], c[1]]); });
  ORDER_COLS.forEach(function (c, i) { rows.push([SH.orders, colLetter_(i + 1) + ': ' + c[0], c[1]]); });
  QUERY_COLS.forEach(function (c, i) { rows.push([SH.queries, colLetter_(i + 1) + ': ' + c[0], c[1]]); });
  DEFAULT_QUERIES.forEach(function (q) { addSheet(q[0], [q[0], q[2], q[3]]); });
  rows.push(['كلمات مهمة', 'نسبة الشراء', 'من كل 100 زيارة كام واحد اشترى. 2% = 2 من كل 100.']);
  rows.push(['كلمات مهمة', 'آخر لمسة / أول لمسة', 'آخر لمسة = المكان اللي الزبون جه منه وهو بيشتري. أول لمسة = المكان اللي عرفك منه أول مرة.']);
  rows.push(['كلمات مهمة', 'UTM', 'كلام بيتضاف في آخر اللينك (زي ?utm_source=instagram&utm_campaign=offer_nov) عشان نعرف الزبون جه من أنهي حملة. حطه في كل لينك بتنشره: utm_source = المكان (instagram, whatsapp)، utm_campaign = اسم العرض.']);
  rows.push(['كلمات مهمة', 'الخروج السريع (Bounce)', 'كام % دخل الصفحة وخرج على طول من غير ما يعمل حاجة.']);
  rows.push(['كلمات مهمة', 'غير معروف / —', 'شوبيفاي معندوش المعلومة دي (مثلاً الزبون كتب اللينك بإيده) أو مفيش رقم يتحسب.']);
  rows.push(['الأمان', '-', 'الـ Client Secret مش بيفضل في الشيت: بيتخزن في مكان مخفي جوه السكربت. «مسح كل الـ Secrets» بيمسحهم.']);
  sh.getRange(HDR, 1, rows.length, 3).setValues(rows).setVerticalAlignment('top').setWrap(true);
  sh.getRange(HDR, 1, 1, 3).setFontWeight('bold').setBackground(HEADER_BG).setFontColor(HEADER_FG);
  sh.setFrozenRows(HDR);
  sh.setColumnWidth(1, 170); sh.setColumnWidth(2, 220); sh.setColumnWidth(3, 680);
}

// ======================================================================
// Helpers
// ======================================================================
function first_(r) { return r[0]; }
function round3_(x) { return Math.round(x * 1000) / 1000; }
function esc_(s) { return String(s).replace(/"/g, '""'); }
function q_(name) { return "'" + name.replace(/'/g, "''") + "'!"; }
function now_() { return Utilities.formatDate(new Date(), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm'); }
function clearNotes_(sh) { sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearNote(); }

/** رقم يوم (أيام من 1899-12-30) بتوقيت الشيت: بيتفادى مشاكل فرق التوقيت. */
function dateSerial_(d, tz) {
  var p = Utilities.formatDate(d, tz, 'yyyy-MM-dd').split('-').map(Number);
  return Math.round((Date.UTC(p[0], p[1] - 1, p[2]) - Date.UTC(1899, 11, 30)) / 86400000);
}
function serialStr_(n) { return new Date(Date.UTC(1899, 11, 30) + n * 86400000).toISOString().slice(0, 10); }
function toSerial_(v, tz) {
  if (v instanceof Date) return dateSerial_(v, tz);
  var m = String(v || '').trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return Math.round((Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 86400000);
  if (typeof v === 'number' && v > 30000) return Math.floor(v);
  return 0;
}

function colLetter_(n) {
  var s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function parseJson_(res, label) {
  var body = res.getContentText();
  try { return JSON.parse(body); } catch (e) {
    throw new Error(label + ': رد مش JSON (HTTP ' + res.getResponseCode() + '): ' + (body ? body.slice(0, 300) : '(رد فاضي)'));
  }
}

/** صندوق الشرح: 3 صفوف (العنوان، بيعرض إيه، تستفيد منه إزاي). */
function docBlock_(sh, row, col, width, doc) {
  var lines = [doc[0], 'بيعرض إيه: ' + doc[1], 'تستفيد منه إزاي: ' + doc[2]];
  lines.forEach(function (t, i) {
    var rg = sh.getRange(row + i, col, 1, width);
    rg.breakApart();
    if (width > 1) rg.merge();
    rg.setValue(t).setWrap(true).setVerticalAlignment('middle').setBackground(DOC_BG).setFontColor('#5a4500');
    if (i === 0) rg.setFontWeight('bold').setFontSize(13); else rg.setFontWeight('normal').setFontSize(10);
  });
  sh.setRowHeight(row, 30);
  sh.setRowHeight(row + 1, 48);
  sh.setRowHeight(row + 2, 64);
}

/** ألوان صفوف متبادلة عشان الجدول يتقري بسهولة. */
function band_(range) {
  var sh = range.getSheet();
  var rules = sh.getConditionalFormatRules();
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=ISEVEN(ROW())').setBackground(BAND_2)
    .setRanges([range]).build());
  sh.setConditionalFormatRules(rules);
}

/** رسم بياني بسيط بألوان الداشبورد. */
function chart_(sh, type, ranges, row, col, title, w, h, extra) {
  var b = sh.newChart().setChartType(type);
  ranges.forEach(function (r) { b = b.addRange(r); });
  b = b.setNumHeaders(1).setPosition(row, col, 8, 8)
    .setOption('title', title).setOption('width', w || 600).setOption('height', h || 320)
    .setOption('titleTextStyle', { color: '#2d1b3d', fontSize: 14, bold: true })
    .setOption('legend', { position: 'bottom' })
    .setOption('colors', ['#2d1b3d', '#c9a227', '#1f8a8a', '#d1495b', '#6c8ebf', '#8a6d3b', '#57bb8a']);
  Object.keys(extra || {}).forEach(function (k) { b = b.setOption(k, extra[k]); });
  sh.insertChart(b.build());
}

function removeCharts_(sh) { sh.getCharts().forEach(function (c) { sh.removeChart(c); }); }

function header_(sh, row, cols) {
  sh.getRange(row, 1, 1, cols.length).setValues([cols.map(first_)])
    .setNotes([cols.map(function (c) { return c[1]; })]).setFontWeight('bold').setBackground(HEADER_BG).setFontColor(HEADER_FG).setWrap(true);
}

function prepSheet_(ss, name, docWidth) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  removeCharts_(sh);
  sh.setConditionalFormatRules([]);
  sh.clear();
  clearNotes_(sh);
  sh.setRightToLeft(true);
  docBlock_(sh, 1, 1, docWidth, SHEET_DOCS[name]);
  sh.setFrozenRows(HDR);
  return sh;
}

/** بيكتب جدول: الشرح في الصفوف 1-3، العناوين في صف 5، البيانات من صف 6. */
function writeTable_(ss, name, values, colDefs, doc) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  removeCharts_(sh);
  sh.setConditionalFormatRules([]);
  sh.clear();
  clearNotes_(sh);
  sh.setRightToLeft(true);
  var width = values.length ? values[0].length : 1;
  if (doc) docBlock_(sh, 1, 1, Math.max(width, 6), doc);
  if (!values.length) return sh;
  values = values.map(function (r) { r = r.slice(0, width); while (r.length < width) r.push(''); return r; });
  sh.getRange(HDR, 1, values.length, width).setValues(values);
  var hdr = sh.getRange(HDR, 1, 1, width).setFontWeight('bold').setBackground(HEADER_BG).setFontColor(HEADER_FG).setWrap(true);
  if (colDefs) hdr.setNotes([colDefs.map(function (c) { return c[1]; })]);
  sh.setFrozenRows(HDR);
  if (values.length === 1) sh.getRange(HDR + 1, 1).setValue('مفيش بيانات في الفترة دي.');
  else band_(sh.getRange(HDR + 1, 1, values.length - 1, width));
  sh.setColumnWidths(1, width, 130);
  return sh;
}

function setStatus_(msg) {
  Logger.log(msg);
  var sh = settingsSheet_(), gr = globalRows_(sh);
  sh.getRange(gr.last, 2).setValue(now_());
  sh.getRange(gr.status, 2).setValue(msg);
}

function toast_(msg) { try { SpreadsheetApp.getActive().toast(msg, 'Shopify', 8); } catch (e) { Logger.log(msg); } }
