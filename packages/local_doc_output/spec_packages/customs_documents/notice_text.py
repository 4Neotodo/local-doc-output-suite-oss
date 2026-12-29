"""把识别和制单过程中记下的问题写成用户看得懂的提示：同一原因合成一条，写明哪份文件哪一行、
单据里现在是什么、怎么办。只改写法，不改问题本身、分级和取值；页面提示和《制作检查报告》共用。"""
from __future__ import annotations

import re
from pathlib import PurePosixPath

from .notice_adapter import _FIELDS, build_ref_map, display_field_name, locations, sanitize_text

FIX='请核对原件，改好后重新生成；也可以直接在生成的单据上改。'
NOTE='请在《本次补充信息》里写明，再重新生成；也可以直接在生成的单据上填。'
NOTHING='无需处理'
BL='请先用“BL审核及最终单据”生成这份 PL，再重新生成；也可以直接在生成的单据上填。'
MEASURES=(('cartons','箱数'),('pallets','托数'),('net_weight','净重'),('gross_weight','毛重'),('volume','体积'))
MEASURE_FIELDS={'cartons','pallets','pallet_cartons','loose_cartons','net_weight','gross_weight','volume','total_volume','total_gross_weight',
                'total_net_weight','total_cartons','total_pallets','packing_role','carton_kind','packaging','package_group','customs_count_basis'}

# 核对没有通过的项目：{w} 是位置，status 表示把单据里现在的箱数、重量等写出来。
REVIEWS={
    'CUSTOMS_COUNT_UNRESOLVED':('报关件数没有核实','{w}：看不出报关件数按纸箱算还是按别的包装算。',FIX,True),
    'PALLET_BASIS_MISSING':('托数没有核实','{w}：看不出实际几托，或一托装了哪几行货。',FIX,True),
    'PACKAGING_GROUP_UNRESOLVED':('看不出哪几行货共用一托','{w}：看不出哪几行货装在同一托。',FIX,True),
    'PACKAGING_SCOPE_UNRESOLVED':('箱数、重量或体积没有核实','{w}：看不出箱数、重量或体积是这一行的，还是几行合计的。',FIX,True),
    'PACKAGING_CLASSIFICATION_CONFLICT':('托内箱和散箱没有核实','{w}：看不出这些箱子是装在托上的，还是散箱。',FIX,True),
    'SOURCE_METRIC_MISMATCH':('原件的合计和明细对不上','{w}：原件写的合计和各行加起来不一样。',FIX,True),
    'ESSENTIAL_BUYER_MISSING':('没有核实买方','{w}：没有找到写明买方的地方。',NOTE,False),
    'BUYER_ADDRESS_SOURCE_REVIEW':('买方地址没有核实','{w}：没有找到买方地址，或看不出写的是不是买方的地址。',NOTE,False),
    'ESSENTIAL_UNIT_MISSING':('没有写清数量单位','{w}：没有写清数量的单位。',FIX,False),
    'ESSENTIAL_AMOUNT_MISSING':('没有写清金额','{w}：没有写清金额，也没有可以算出金额的数量和单价。',FIX,False),
    'FACTORY_IDENTITY_UNRESOLVED':('看不出是哪家工厂的货','{w}：看不出是哪家工厂的货。','请在 PL 里写上工厂名称后重新生成。',False),
    'IDENTIFIER_ROLE_UNRESOLVED':('货号没有核实','{w}：看不出这个编号是客户货号、工厂货号还是别的编号。',FIX,False),
    'SOURCE_AMOUNT_SCOPE_REVIEW':('金额没有核实','{w}：看不出金额是整票货值、这次付款，还是几处写得不一样。',FIX,False),
    'SOURCE_FIELD_DEPENDENCY_UNRESOLVED':('有内容没有核实','{w}：有内容在原件里找不到完整依据。',FIX,False),
    'SOURCE_FIELD_CONTRACT_UNRESOLVED':('有数值没有核实','{w}：看不出有的数值是什么、按什么算。',FIX,False),
    'SOURCE_ROW_ROLE_UNRESOLVED':('补充内容没有核实','{w}：看不出这一行补充要改哪些货物。',NOTE,False),
    'DOCUMENT_CAPABILITY_UNRESOLVED':('看不出是不是本次的装箱资料','{w}：看不出这份资料是不是本次实际装箱的资料。',FIX,True),
    'CLASSIFICATION_SEMANTIC_REVIEW':('看不出是不是货物行','{w}：看不出这一行是货物、合计还是说明。',FIX,False),
    'CUSTOMS_COUNT_EXCEPTION_REVIEW':('报关件数没有按纸箱算','{w}：报关件数没有按纸箱数算，原件是不是要求这样报还没核实。',FIX,True),
    'MARK_LABELS_NOT_COPIED':('唛头可能没抄全','{w}：唛头下面还有几行栏目文字没有抄进来。','请对照箱上实际印的唛头，需要时在单据上补。',False),
    'MASTER_BRAND_TYPE_NOT_BOUND':('没有品牌类型','{w}：《报关品名信息表》这一行没有品牌类型，报关单上留空。','请在报关单上补填，并把《报关品名信息表》补全。',False),
}
REVIEW_FALLBACK=('有内容没有核实','{w}：有内容没能和原件核对上。',FIX,False)

# 制单时发现的问题，按原因开头对应。title 为空时用“某项需要核对”。{f}＝栏目名，{v}＝原值。
REASONS=(
    ('此处结构或来源未通过校验','{f}没有读准，没有采用','{w}的{f}没有读准，没有采用。',FIX),
    ('所选原值未通过来源绑定','{f}没有读准，没有采用','{w}的{f}没有读准，没有采用。',FIX),
    ('包装计量解释缺少有效来源依据','{f}没有核实','{w}：看不出{f}是一行的，还是几行合计的。原件的数保留。',FIX),
    ('保留原值；计量范围或乘数依据不足','{f}没有算进合计','{w}：看不出{f}是每箱、每托还是合计，没有算进总数。',FIX),
    ('本组范围无完整确定总量','没有{f}，已留空','{w}的{f}没有完整的依据，已留空。',FIX),
    ('本组件数或统计范围未确认','没有报关件数，已留空','{w}的报关件数没有核实，已留空。','请核对纸箱数后在报关单上填；没有纸箱或要按别的方式报的，照原件填。'),
    ('包材重量和各行货物重量无法核对一致','毛重没有核对上','{w}：各行货物毛重加包材重量，和原件写的整票毛重对不上。现在用的是原件的整票毛重，没有另外加包材。',FIX),
    ('同范围净重大于毛重','净重大于毛重','{w}的净重大于毛重。',FIX),
    ('同范围源总值与完整明细合计冲突','{f}的合计和明细对不上，已留空','{w}：原件写的{f}合计和各行加起来不一样，已留空。{v}',FIX),
    ('同一计量范围存在冲突','{f}有几个不同的数，已留空','{w}：同一批货的{f}在原件里有几个不同的数，合计已留空。{v}',FIX),
    ('源计量范围交叉','{f}没有加出合计，已留空','{w}：原件里几处{f}包含的货物有重叠，没法直接相加，已留空。',FIX),
    ('源计量范围跨越当前票','{f}没有拆开，已留空','{w}：原件的{f}是和别的单据合在一起写的，没有按数量拆，已留空。',FIX),
    ('表头原值不是已确认整票总量','表头的{f}没有采用','{w}：看不出表头写的{f}是不是整票合计，没有采用。',FIX),
    ('原表该列各行相加与原件合计一致','{f}按原件各行的数填','{w}：各行{f}加起来和原件合计一致，已经是多托合计，按原件的数填。',NOTHING),
    ('明确托数与已绑定连续托号范围冲突','托数和托号对不上','{w}：写的托数和托号范围对不上，没有采用。',FIX),
    ('同一已确认物理范围的乘数来源冲突','{f}有几个不同的数','{w}：同一批货的{f}有几个不同的数，没有采用。',FIX),
    ('本行乘数与同范围已绑定来源冲突','{f}有几个不同的数','{w}：这一行的{f}和别处写的不一样，没有采用。',FIX),
    ('按每托乘托数与按原值都与原件合计不符','{f}看不出是每托还是合计，已留空','{w}：看不出这格{f}是一托的，还是几托合计的，两种算法都和原件合计对不上，已留空。',FIX),
    ('每托原格是否已是多托合计无法确认','{f}看不出是每托还是合计，已留空','{w}：看不出原件的{f}是一托的，还是几托合计的，合计已留空。',FIX),
    ('毛重明确未含托重但补加范围不闭合','没有毛重，已留空','{w}：原件的毛重不含托盘，托盘重量又没有完整的依据，已留空。',FIX),
    ('原毛重是否已含托重不明确','毛重可能没含托盘','{w}：看不出原件的毛重含不含托盘，没有另外加托盘重量。',FIX),
    ('托内箱/散箱解释与已确认托组范围冲突','托内箱和散箱没有分开填','{w}：看不出这些箱子是装在托上的，还是散箱，托内箱数和散箱数已留空。',FIX),
    ('托内箱与散箱范围尚未完整识别','托内箱和散箱没有分开填','{w}：没有分清哪些箱子在托上、哪些是散箱，托内箱数和散箱数已留空。',FIX),
    ('PL没有上游给出的包装组','共用一托的货没有拆开','{w}：这份 PL 没写明哪几行货共用一托，共用托的托数、重量和体积没有填。',BL),
    ('该组货物的包装或柜号无法核对一致','包装或柜号对不上','{w}：这几行货的包装或柜号前后不一致。',FIX),
    ('共享包装来源未通过校验','看不出哪几行货共用一托','{w}：看不出哪几行货装在同一托，没有采用。',FIX),
    ('共享包装成员与已识别原货物范围','看不出哪几行货共用一托','{w}：合并的格子和货物行对不齐，看不出哪几行货装在同一托，没有采用。',FIX),
    ('原Invoice完整明细与源总额不一致','发票总额和明细对不上','{w}：发票写的总额和各行加起来不一样，各行金额照原件填，没有凑平。{v}',FIX),
    ('未知金额留空，已知金额仅作小计','没有金额，已留空','{w}没有取到金额，已留空，总额也没有填。',FIX),
    ('共享计价跨报关行或组','没有金额，已留空','{w}：几行货合写一个金额，看不出怎么分，已留空。',FIX),
    ('数量及原单位已闭合，但Invoice缺少','没有销售金额，已留空','{w}：数量对得上，但发票上没有金额，也没有单价，已留空。',FIX),
    ('明确PL金额的范围、币种或合计未与Invoice闭合','PL 和发票的金额对不上','{w}：PL 上的金额和发票对不上，没有用 PL 的金额。{v}',FIX),
    ('装箱单金额的计价方式不明','没有核实销售金额','{w}：看不出 PL 上的金额怎么算出来的，也没有对应的发票。',FIX),
    ('Invoice/PL数量或单位未闭合','发票和 PL 的数量对不上','{w}：发票和 PL 的数量或单位对不上，按 PL 的数量填，没有分摊销售金额。{v}',FIX),
    ('逐行显示与源精度合计存在尾差','金额有四舍五入的尾差','{w}：各行金额四舍五入后相加，和总额差一点，没有调整。{v}',NOTHING),
    ('金额口径未知','没有写明金额口径，没有采用','{w}：没写明是销售金额还是采购金额，没有采用。','请在“BL审核及最终单据”里补明后重新生成。'),
    ('混合单位表头不能证明本行单位','没有写清报关单位','{w}：表头写了几种单位，看不出这一行是哪一种，数量和单价没有填。',FIX),
    ('源数量与报关单位不同且缺少换算依据','报关数量没有填','{w}：原件的单位和报关单位不同，又没有写怎么换算，数量没有填。',FIX),
    ('不同单位缺少换算依据','没有法定数量，已留空','{w}：原件的单位和法定单位不同，又没有写怎么换算，法定数量已留空。','请在报关单上填法定数量。'),
    ('缺少本次用户填写的R','没有汇率，美元金额已留空','{w}：没有填本次汇率，美元金额和单价已留空。','请重新生成，按提示填写本次汇率。'),
    ('缺本次范围、含税依据或人民币采购金额','没有采购金额，已留空','{w}：看不出本次的含税人民币采购金额，已留空，没有用整张采购订单或销售价代替。','请补上本次的采购金额后重新生成。'),
    ('币种未配置金额精度','币种没有核实','{w}：不确定这个币种要保留几位小数，先按两位填。',FIX),
    ('币种未知','没有写币种','{w}：没有写币种，没有和别的金额相加。',FIX),
    ('缺少本票明确来源','没有{f}，已留空','{w}：资料里没有写{f}，已留空。',NOTE),
    ('PL表头未给出起运地','没有起运地，已留空','{w}：PL 上没有写起运地，发票的 From 和报关单的离境口岸已留空。',NOTE),
    ('工厂PL表头无起运地','起运地按 SO 填','{w}：PL 上没有写起运地，发票的 From 和报关单的离境口岸按 SO 的装货港填。','请核对。'),
    ('PL Date未确定','没有 PL 日期，已留空','{w}：没有写 PL 日期，已留空。',NOTE),
    ('同组多份PL Date不同','PL 日期不一致，已留空','{w}：几份 PL 的日期不同，单据上的日期已留空。{v}','请在单据上填要用的日期。'),
    ('PL未给出明确成交方式','没有成交方式，已留空','{w}：PL 上没有写成交方式，已留空。',NOTE),
    ('成交方式原文中没有唯一的标准贸易术语','没有成交方式，已留空','{w}：写的成交方式认不出是哪一种（如 FOB、CIF），报关单上已留空。',NOTE),
    ('SO装货港没有英文港名','没有英文装货港，已留空','{w}：SO 上没有英文港名，合同的装运口岸已留空。','请在合同上填英文港名。'),
    ('本票PL没有可采用的最终目的国','没有最终目的国，已留空','{w}：PL 上没有写最终目的国，报关单上已留空。','请在报关单上填；也可以补上 PL 或 SO 后重新生成。'),
    ('本票与当前中国原产模板范围不同','原产国不是中国','{w}：原件写的原产国不是中国。{v}',FIX),
    ('PL没有上游给出的品牌状态','没有写明品牌，先填“未知”','{w}：PL 没写明有没有品牌，报关单上先填“未知”，没有当成无牌。',BL),
    ('上游交换表的品牌状态为','没有写明品牌','{w}：PL 里的品牌是“未知”，或没写品牌名称，没有当成无牌。',FIX),
    ('工厂PL没有写明品牌或无牌','没有写明品牌','{w}：没有写品牌，也没有写无牌，没有当成无牌。',FIX),
    ('基础默认与本票明确事实分开保留','{f}和基础表不一样','{w}：{f}按本票资料填，和《报关品名信息表》写的不一样。',NOTHING),
    ('本票写明的工厂与基础表不一致','工厂和基础表对不上','{w}：写的工厂和《报关品名信息表》不一样，按本票资料填。{v}',FIX),
    ('商品没有找到明确的对应记录','没找到对应的报关品名','{w}：在《报关品名信息表》里没找到对应的一行，按原描述填，没有和别的货合并。','请补全《报关品名信息表》后重新生成，或直接在报关单上填。'),
    ('缺少明确来源编码','没有商品编码，已留空','{w}没有商品编码，已留空。','请在报关单上填，或补全《报关品名信息表》后重新生成。'),
    ('缺少商品申报要素','没有{f}，已留空','{w}没有{f}，已留空。','请在报关单上填，或补全《报关品名信息表》后重新生成。'),
    ('未明确选择唯一报关公司','没有确定报关抬头','{w}：没写明用哪家公司报关，或《公司开票信息表》里找不到这家公司。{v}','请在《本次补充信息》里写明报关抬头，或补全《公司开票信息表》，再重新生成。'),
    ('所选公司基础档行未取得','《公司开票信息表》没有{f}，已留空','{w}没有{f}，单据上已留空。','请补全《公司开票信息表》后重新生成。'),
    ('本组已选报关抬头，公司类型尚未确认','没有报关公司类型，已留空','{w}：没写明这家公司是哪一类，《出口公司对应表》这一栏已留空。','请在《公司开票信息表》里补上后重新生成，或直接在《出口公司对应表》里填。'),
    ('Invoice单据主体不是已确认报关选择','发票上的公司没有当成报关抬头','{w}：发票上的公司不一定就是报关抬头，没有直接采用。{v}',NOTE),
    ('报关抬头或适用范围未确定','有货物没有生成报关单','{w}没有确定报关抬头，没有生成报关单。','请在《本次补充信息》里写明这些货用哪个报关抬头，再重新生成。'),
    ('这些货物的报关抬头尚未确认','有货物没有确定报关抬头','{w}：没有确定报关抬头。','请在《本次补充信息》里写明这些货用哪个报关抬头，再重新生成。'),
    ('同一货物有多个未分配抬头','有货物没有确定报关抬头','{w}：同一行货可能属于几个报关抬头。','请在《本次补充信息》里写明用哪个报关抬头，再重新生成。'),
    ('多票时无法确定补充表归属','补充信息没有采用','{w}：看不出是给哪一票的，没有采用。','请在《本次补充信息》里写上发票号后重新生成。'),
    ('这一行补充适用于哪些货物还需核对','补充信息没有采用','{w}：看不出要改哪些货物，没有采用。','请在《本次补充信息》里写清发票号和货物后重新生成。'),
    ('补充内容适用于哪些货物还需核对','补充信息没有采用','{w}：看不出要改哪些货物，原来的内容没有改。','请在《本次补充信息》里写清发票号和货物后重新生成。'),
    ('关系缺少有效角色或模型明确同一性确认','发票和 PL 没有对上','{w}：没能确认和 PL 哪一行是同一批货。',FIX),
    ('可能对应多条发票明细','没有对上发票的哪一行，金额待核对','{w}：可能对应发票上的好几行，按 PL 原样保留，金额要核对。',FIX),
    ('Invoice行未与本次PL建立明确关联','发票上有货物没有对上 PL','{w}：在 PL 里没找到对应的货，没有当成本次出货。',FIX),
    ('未找到对应PL','没有找到对应的 PL','{w}：没有找到对应的 PL，只按发票填。','请补放 PL 后重新生成。'),
    ('可能对应多条采购订单明细','没有对上采购订单的哪一行','{w}：可能对应采购订单上的好几行，采购价格已留空。',FIX),
    ('已关联采购订单，尚无可确认的业务行号','采购订单没有行号','{w}：采购订单上没写行号，《出口公司对应表》只填到订单号。','需要行号时请直接在《出口公司对应表》里填。'),
    ('唛头含没有具体值的栏目标签','唛头里有没填内容的栏目','{w}：唛头里有的栏目后面是空的，已照原文抄。',None),
    ('模板或明确装运期已过','装运期已经过了','{w}：装运期早于今天，没有自动改。{v}','请在合同上改。'),
    ('买方自理模板与本票成交方式存在冲突','保险条款要核对','{w}：成交方式是 CIF 或 CIP，合同上还写着保险由买方自理。','请在合同上改。'),
    ('部分源列语义尚未完整确认','1039 专用PL 有的列没有照搬','{w}：有的列看不出是货物资料还是联系方式，没有写进 1039 专用PL。','请对照原 PL，需要时补上。'),
    ('来源冲突，四单统一留空','{f}有几种写法，已留空','{w}：{f}在资料里有几种不同的写法，已留空。{v}','请在单据上填正确的一个。'),
    ('本次装箱单由其他方式生成','PL 不是从提单审核生成的','{w}不是从“BL审核及最终单据”生成的，报关信息是从表里读的，请多核对一遍。',
     '建议以后先用“BL审核及最终单据”生成 PL 再做报关；这次的单据已照常生成，不用重做。'),
    ('模型分配中的该成员已确认为说明行','有一行说明没有当成货物','{w}是说明文字，没有当成货物。','请核对这一行是不是货物。'),
    ('疑难复核未完成','有内容没有来得及复核','识别服务等太久没有回应，有的内容没有复核，单据照常生成。','请多核对一遍，或稍后重新生成。'),
)
RELATIONS={
    'RELATION_APPLICABILITY_UNRESOLVED':('看不出资料适用哪些货物','{w}：看不出{d}是不是这些货的，没有采用。','请在《本次补充信息》里写明这些货对应哪份资料或哪个报关抬头，再重新生成。'),
    'SUPPLEMENT_SCOPE_UNRESOLVED':('补充信息没有采用','{w}：看不出要改哪些货物，没有采用。','请在《本次补充信息》里写清发票号和货物后重新生成。'),
    'RELATION_AMOUNT_UNRESOLVED':('发票上没有写清金额','{w}：没有写清金额，也没有单价，金额要核对。',FIX),
    'RELATION_QUANTITY_UNIT_UNRESOLVED':('发票和 PL 的数量没有对上','{w}：发票和 PL 的数量或单位没有对上。',FIX),
    'INVOICE_RELATION_MISSING':('发票上有货物没有对上 PL','{w}：在 PL 里没找到对应的货。',FIX),
    'PACKING_OWNERSHIP_UNRESOLVED':('PL 和发票没有一一对上','{w}：没有对上发票的哪一行，或者对上了好几行，金额要核对。',FIX),
    'INVOICE_CUSTOMER_SOURCE_CONFLICT':('客户名称或地址前后不一致','{w}：客户的开票资料在几处写得不一样。',FIX),
    'PRODUCT_RELATION_MISSING':('没找到对应的报关品名','{w}：在《报关品名信息表》里没找到对应的一行。','请补全《报关品名信息表》后重新生成，或直接在报关单上填。'),
    'PRODUCT_IDENTITY_EVIDENCE_REQUIRED':('报关品名没有核实','{w}：对应《报关品名信息表》的哪一行没有核实，品名、编码、材质这些要核对。','请核对报关单上的品名和申报要素，不对的直接改。'),
}
_LABELS={'packing_role':'“是不是本次装箱资料”','carton_kind':'“托内箱还是散箱”','declaration_group_scope':'“报关信息适用哪些货物”',
         'total_volume':'总体积','total_gross_weight':'总毛重','total_net_weight':'总净重','total_cartons':'总箱数','total_pallets':'总托数',
         'total_quantity':'总数量','customs_count_basis':'“报关件数按什么算”','amount_basis':'“金额是销售还是采购”','product_id':'货号',
         'hs_code':'商品编码','brand_type':'品牌类型','final_country':'最终目的国','origin':'原产国','pi_number':'PI 号','来源结构':'一部分内容'}
_PURCHASE=re.compile(r'采购订单|采购PO|po_number')
_UNCHECKED=re.compile(r'无法(?:核对|确认|核实)([^，。；（）]+)')


def _label(field):
    text=_LABELS.get(field) or display_field_name(field) or '有的内容'
    return '一部分内容' if re.search(r'[a-z]_[a-z]',text) else text


def _rows(numbers):
    numbers=sorted(set(numbers));parts=[]
    while numbers:
        first=last=numbers.pop(0)
        while numbers and numbers[0]==last+1:last=numbers.pop(0)
        parts.append(str(first) if first==last else f'{first}–{last}')
    return '第 '+'、'.join(parts)+' 行'


class _Places:
    def __init__(self,model,ref_map):
        self.refs=ref_map;self.names={}
        for ticket in (model or {}).get('tickets',[]):
            name=PurePosixPath(str(ticket.get('output_file') or '')).name
            invoices='、'.join(map(str,ticket.get('source_invoices') or ()))
            self.names[ticket['id']]=f'《{name}》' if name else (f'发票 {invoices} 的' if invoices else '有的')+'货物'

    def text(self,sources):
        """《文件》“表”第 3、5–7 行；同一文件只写一次文件名。"""
        order,rows,cells=[],{},{}
        for source in sources:
            if source in self.names:
                if (self.names[source],'') not in order:order.append((self.names[source],''))
                continue
            for loc in locations(source):
                name=f"《{loc['file']}》"
                key=(name,str(loc.get('sheet') or ''))
                if key not in order:order.append(key)
                row=loc.get('row')
                if row is None and loc.get('cell_range'):
                    cells.setdefault(key,[]).append(loc['cell_range'])
                    row=int(re.search(r'\d+',loc['cell_range']).group())
                if row:rows.setdefault(key,[]).append(row)
        result=[];last=None
        for key in order:
            name,sheet=key
            if not rows.get(key) and any(k[0]==name and rows.get(k) for k in order):continue
            place=(f'“{sheet}”表' if sheet else '')+(_rows(rows[key]) if rows.get(key) else '')
            result.append(place if name==last and place else name+place);last=name
        return '、'.join(result)


def _values(raw,refs):
    if raw in (None,'',[],{}):return ''
    if isinstance(raw,dict) and {'detail','source'}<=set(raw):return f"原件写 {raw['source']}，明细加起来 {raw['detail']}。"
    if isinstance(raw,dict) and {'invoice','packing'}<=set(raw):return f"发票 {raw['invoice']}，PL {raw['packing']}。"
    if isinstance(raw,dict) and {'displayed','source_total','difference'}<=set(raw):return f"相加 {raw['displayed']}，总额 {raw['source_total']}，差 {raw['difference']}。"
    facts=raw if isinstance(raw,list) else [raw]
    shown=[]
    for item in facts:
        value=item.get('value') if isinstance(item,dict) else item
        if value in (None,'') or isinstance(value,(dict,list)):continue
        text=sanitize_text(str(value),refs).strip()
        if text and text not in shown:shown.append(text)
    return '写的是'+'、'.join(f'“{text}”' for text in shown[:6])+'。' if shown else ''


def _ticket_status(tickets,places):
    """单据里现在的箱数、重量和体积：有值的照写，空的写明留空。"""
    parts=[]
    for ticket in tickets:
        if ticket['id'] not in places.names or not ticket.get('output_file'):continue
        packaging=ticket.get('packaging') or {}
        filled='、'.join(f'{label} {packaging[key]}' for key,label in MEASURES if packaging.get(key) not in (None,''))
        empty='、'.join(label for key,label in MEASURES if packaging.get(key) in (None,''))
        text='；'.join(part for part in (f'现在填的是{filled}' if filled else '',f'{empty}留空' if empty else '') if part)
        parts.append(places.names[ticket['id']]+text)
    return '；'.join(parts)+'。' if parts else ''


def _tickets_of(issue,tickets):
    scope=issue.get('source_review_scope') or {}
    rows,documents=set(scope.get('rows',())),set(scope.get('documents',()))
    sources=str(issue.get('source') or '').split(' → ')
    found=[]
    for ticket in tickets:
        goods=ticket.get('source_goods',[])
        lines=[place for line in ticket.get('lines',[]) for place in line.get('sources',[])]
        if (issue.get('source')==ticket['id'] or rows.intersection(rid for g in goods for rid in [g.get('id'),*g.get('source_ids',[])])
                or documents.intersection(did for g in goods for did in g.get('source_document_ids',[]))
                or not rows and not documents and any(place==source or place.startswith(source+' / ') for place in lines for source in sources if source)):
            found.append(ticket)
    return found


def _relation_parts(issue,relations,documents):
    """跨资料没有对上的，拆成具体原因和行，不显示内部代号。"""
    where={row['id']:row.get('location') for doc in documents or () for row in doc.get('rows',())}
    files={doc['id']:doc.get('source') for doc in documents or ()}
    grouped={}
    for item in ((relations or {}).get('relation_review') or {}).get('diagnostics',()):
        code=item.get('code')
        if code not in RELATIONS:continue
        rows=[item.get(key) for key in ('packing_row','invoice_row','goods_row','correction_row')]+list(item.get('goods_rows') or ())
        rows+=list((item.get('allowed_scope') or {}).get('goods_rows') or ())
        match=re.match(r'\$\.(packing_links|product_candidates)\[(\d+)\]',str(item.get('path') or ''))
        links=(relations or {}).get(match.group(1),[]) if match else []
        if match and not any(rows) and int(match.group(2))<len(links):
            link=links[int(match.group(2))];rows+=[link.get('goods_row'),link.get('invoice_row')]
        entry=grouped.setdefault(code,{'where':[],'files':[]})
        entry['where']+=[where[row] for row in rows if where.get(row)]
        entry['files']+=[files[doc] for doc in item.get('available_documents') or () if files.get(doc)]
        if not entry['where']:entry['where']+=[files[doc] for doc in item.get('source_documents') or () if files.get(doc)]
    return grouped


def _bare(action):
    return str(action or '').strip().rstrip('。；; ')


def _cell_positions(text):
    """只展开全角括号中的位置列表、表名后的地址和同句续列的位置。"""
    cell = r'([A-Z]{1,3})([1-9][0-9]{0,6})'
    address = rf'{cell}(?::{cell})?(?![A-Za-z0-9_:-]|\.[A-Za-z0-9]|\s*纸)'
    positions = rf'（\s*{address}(?:\s*[、，,；;]\s*{address})*\s*）'
    seen = False

    def label(match):
        col, row, end_col, end_row = match.groups()
        rows = f'{row}–{end_row}' if end_row and row != end_row else row
        cols = f'{col}–{end_col}' if end_col and col != end_col else col
        return f'第 {rows} 行 {cols} 列'

    def replace(match):
        nonlocal seen
        if match['stop']:
            seen = False
        elif not match['more'] or seen:
            seen = True
            return re.sub(address, label, match[0])
        return match[0]

    # A1“1。说明”、A2“2。说明”：格子原文中的句号不结束外层列举。
    pattern = rf'{positions}|(?:表|单元格|(?P<more>[、，,；;]))[ \t]*{address}|(?P<stop>[。！？!?](?![^“”\n]*”)|\n)'
    return re.sub(pattern, replace, text)


def render_issues(model,failures,*,documents=None,tag_files=None,relations=None,known=()):
    """返回合并后的提示；每条带 level、category、kind、field、title、message、action、sources、where。"""
    refs=build_ref_map(model,documents=documents,tag_files=tag_files)
    places=_Places(model,refs);tickets=(model or {}).get('tickets',[])
    issues=[*(model or {}).get('issues',[]),*failures]
    blank_measures={_label(str(issue.get('field') or '')) for issue in issues if str(issue.get('reason') or '').startswith('本组范围无完整确定总量')}
    without_so=any(issue.get('field')=='SO' for issue in issues)
    groups={}
    def add(issue,level,category,kind,title,sentence,action,sources,*,docs=(),values='',status=False,line=None):
        key=(level,category,kind,title,sentence,action,values,sources[0] if line and sources else '')
        entry=groups.setdefault(key,{'level':level,'category':category,'kind':kind,'field':str(issue.get('field') or ''),'title':title,
            'sentence':sentence,'action':action,'values':values,'lines':[],'raw':[],'docs':[],'tickets':[],'status':status,'count':0})
        entry['count']+=1
        if line:entry['lines'].append(line)
        entry['raw']+=[source for source in sources if source and source not in entry['raw']]
        entry['docs']+=[doc for doc in docs if doc not in entry['docs']]
        if status:entry['tickets']+=[t for t in _tickets_of(issue,tickets) if t not in entry['tickets']]
    for issue in issues:
        field=str(issue.get('field') or '');reason=str(issue.get('reason') or '')
        level,category=_FIELDS.get(field,('general','supplement'))
        level=issue.get('notice_level',level);category=issue.get('notice_category',category)
        kind=issue.get('kind','uncertain')
        if level!='explanation':level='important' if issue.get('important',level=='important') else 'general'
        if kind=='info':level='explanation'
        source=str(issue.get('source') or '')
        sources=[] if source=='来源关系' else [source]
        label=_label(field);values=_values(issue.get('values'),refs)
        raw_action=str(issue.get('action') or '').strip()
        action=NOTHING if _bare(raw_action)==NOTHING else sanitize_text(raw_action,refs)
        code=issue.get('source_review_code')
        if level=='explanation':
            add(issue,level,category,kind,label+'说明','{w}：'+sanitize_text(reason,refs),action or NOTHING,sources)
            continue
        if field=='SO' and issue.get('without_so'):
            detail=issue['without_so']
            add(issue,level,category,kind,'当前是缺 SO 情况下的输出',without_so_text(detail,places),'请核对装运港、目的港和目的国，不对的直接在单据上改。',sources)
            continue
        if without_so and kind=='missing' and _bare(raw_action)==NOTHING and label in {'装运港','起运港','目的港','目的国'}:
            continue  # 同一件事已写在缺 SO 那一条
        if field=='关系语义复核':
            parts=_relation_parts(issue,relations,documents)
            for name,part in parts.items():
                title,sentence,fix=RELATIONS[name]
                add(issue,level,category,kind,title,sentence,fix,part['where'],docs=list(dict.fromkeys(part['files'])))
            if parts:continue
        blank=re.match(r'(.+?)在SO类资料和PL中都没有，(.+?)相应留空',reason)
        if blank:
            add(issue,level,category,kind,f'没有{blank.group(1)}，已留空',f'{{w}}：SO 和 PL 上都没有写{blank.group(1)}，{blank.group(2)}已留空。','请在单据上填；也可以补上 SO 后重新生成。',sources)
            continue
        if field=='申报要素' and '待补充：' in reason:
            gaps=reason.split('待补充：',1)[1].split('；本次未取得',1)[0]
            gaps=re.sub(r'([^；（]+)（第([^）]*)行）',lambda m:f'第 {m.group(2)} 行没有{m.group(1)}',gaps)
            add(issue,level,category,kind,'申报要素没有填全','{w}：'+gaps+'。','请在报关单上补填，或补全《报关品名信息表》后重新生成。',sources)
            continue
        if field=='对应表匹配键':
            missing='、'.join((issue.get('values') or {}).get('missing_fields',())).replace('Invoice号','发票号')
            add(issue,level,category,kind,f'《出口公司对应表》没有{missing}','{w}：资料里没有写'+missing+'，《出口公司对应表》这一栏留空。',
                '需要时请直接在表里补填。',sources)
            continue
        if field=='多报关公司类型':
            detail=issue.get('values') or {}
            numbers='；'.join(f'{name}第 {"、".join(map(str,filter(None,detail.get(key) or ())))} 行' for key,name in (('invoice_lines','发票'),('po_lines','采购订单')) if any(detail.get(key) or ()))
            add(issue,level,category,kind,'同一发票和采购订单用了几类报关公司',
                f"发票 {detail.get('invoice')}、采购订单 {detail.get('po')} 对应 {'、'.join(map(str,detail.get('companies',())))}（{'、'.join(map(str,detail.get('types',())))}），"
                '都已列在《出口公司对应表》，没有自动拆单，也没有分摊采购成本。涉及 {w}'+(f'（{numbers}）' if numbers else '')+'。','请按实际业务处理，本次可以照常保存。',
                [*detail.get('groups',()),*sources])
            continue
        if field=='文件识别':
            add(issue,level,category,kind,'有文件没有读出来','{w}没有读出来，本次没有用到。','请打开原件看看是否损坏或加密，换一份后重新生成。',sources)
            continue
        if field=='跨文档关联':
            add(issue,level,category,kind,'资料之间没有自动对应','没能自动对上发票、PL 和其他资料，只按各份资料自己写明的内容填。','请逐项核对单据，或稍后重新生成。',sources)
            continue
        if reason.startswith('部分关联未通过ID或角色校验'):
            files=list(dict.fromkeys(doc['source'] for doc in documents or () if doc.get('source')
                                     and doc.get('role') not in {'company_master','product_master','irrelevant'}))
            sentence='有的资料没能确认是同一批货，没有采用，货物归属、数量和金额要核对；其他对得上的照常使用。'
            if files:sentence+='涉及的资料：{d}。'
            add(issue,level,category,kind,'有的资料没有对上',sentence,
                '请核对发票和 PL 上的发票号、货号是否一致；填了《本次补充信息》的，也核对一下。',sources,docs=files)
            continue
        if field=='报关资料生成':
            add(issue,level,category,kind,'有一套单据没有生成','{w}没有生成，其他的不受影响。','请核对这些货物的资料后重新生成。',sources)
            continue
        if code=='SOURCE_CELLS_NOT_COVERED':
            found=re.match(r'(.*)表([A-Z]+)列(?:（表头附近：(.*?)）)?在(\d+)条货物行有内容（如：(.*)），未写入',reason,re.S)
            if found:
                sheet,column,header,_,samples=found.groups()
                named=f'（{header}）' if header else ''
                add(issue,level,category,kind,'原件有内容没有写进单据',f'{{w}}：{column} 列{named}写了“{samples}”，没有写进单据，可能漏了规格、型号或柜号。',
                    '请看一下这一列要不要写进单据，要的话直接补上。',sources)
                continue
        if code:
            title,sentence,fix,status=REVIEWS.get(code,REVIEW_FALLBACK)
            add(issue,level,category,kind,title,sentence,fix,sources,status=status)
            continue
        text=re.sub(r'^.*?行(?:（对应.*?）)?\s+(?=金额口径未知)','',reason)
        rule=next((rule for rule in REASONS if text.startswith(rule[0])),None)
        if rule:
            _,title,sentence,fix=rule
            row=re.fullmatch(r'第(\d+)行金额',field)
            if row:sentence=sentence.replace('{w}','{w}{lines}')
            title,sentence=title.replace('{f}',label),sentence.replace('{f}',label)
            status=field in MEASURE_FIELDS and text.startswith(('此处结构或来源','所选原值未通过'))
            add(issue,level,category,kind,title,sentence.replace('{v}',''),action if fix is None else fix,sources,
                values=values if '{v}' in sentence else '',status=status,line=int(row.group(1)) if row else None)
            continue
        if text.startswith('第') and '缺少有效FILE标签' in text:
            add(issue,level,category,kind,'有内容没有读准，没有采用','识别结果里有一份资料对不上文件，没有采用。','请核对单据内容是否齐全，或重新生成。',sources)
            continue
        if '上游待补：' in reason:
            add(issue,level,category,kind,f'PL 的{label}待补','{w}：'+sanitize_text(reason.split('上游待补：',1)[1],refs)+'。',action,sources)
            continue
        if text.startswith('重新识别后仍不完整：'):
            add(issue,level,category,kind,'识别得不完整','{w}：'+sanitize_text(text.split('：',1)[1],refs),'请对照原件核对，或重新生成。',sources)
            continue
        if text.startswith('该行可能漏了同组共有的描述或规格'):
            words=re.search(r'写有：(.*?)）',text)
            add(issue,level,category,kind,'规格可能没写全','{w}：发票对应的一行还写了'+(f'“{words.group(1)}”' if words else '别的规格')+'，这一行没有。',FIX,sources)
            continue
        # 识别服务自己写的说明：照实转达，只按资料补一句短的。
        if kind=='missing' and _PURCHASE.search(field) and not re.search('客户PO|不能作为',reason) and not any(doc.get('role')=='purchase_order' for doc in documents or ()):
            numbers=list(dict.fromkeys(str(goods['fields']['po_number'].get('value')) for ticket in tickets for goods in ticket.get('source_goods',[])
                                       if isinstance(goods.get('fields',{}).get('po_number'),dict) and goods['fields']['po_number'].get('value')))
            if numbers:
                unchecked='、'.join(dict.fromkeys(m.strip('、 ') for m in _UNCHECKED.findall(reason))) or '采购数量和采购金额'
                add(issue,level,category,kind,'没有放采购订单',f"没有放采购订单 {'、'.join(numbers)}，{unchecked}没法核对。",'需要核对时请补放采购订单后重新生成。',sources)
                continue
        if kind=='missing' and label in blank_measures:level='explanation'  # 已有写明哪份单据留空的那一条
        if _bare(raw_action)==NOTHING and level=='important':level='general'
        title={'missing':f'资料里没有{label}','conflict':f'{label}有几处写得不一样'}.get(kind,f'{label}需要核对')
        add(issue,level,category,kind,title,'{w}：'+sanitize_text(reason,refs),action or FIX,sources,values=values)
    result=[]
    for entry in groups.values():
        where=places.text(entry['raw'])
        sentence=entry['sentence']
        if sentence.startswith('{w}：') and (not where or all(source in sentence for source in entry['raw'])):sentence=sentence[4:]
        docs='、'.join(f'《{doc}》' for doc in entry['docs']) or '有的资料'
        message=_cell_positions(sentence).replace('{lines}',_rows(entry['lines']) if entry['lines'] else '').replace('{w}',where or '资料').replace('{d}',docs)
        if entry['values']:message=message.rstrip('。')+'。'+entry['values']
        if entry['status']:message+=_ticket_status(entry['tickets'],places)
        sources=[]
        for source in entry['raw']:
            lines=next((list(dict.fromkeys(place for line in t.get('lines',[]) for place in line.get('sources',[]))) for t in tickets if t['id']==source),[source])
            for place in lines:
                sources+=[loc for loc in locations(place) if (not known or loc['file'] in known) and loc not in sources]
        result.append({**{key:entry[key] for key in ('level','category','kind','field','title','action','count')},
                       'message':message,'sources':sources,'where':where,'tickets':[s for s in entry['raw'] if s in places.names]})
    return sorted(result,key=lambda item:('important','general','explanation').index(item['level']))


def without_so_text(detail,places):
    """缺 SO 时补了哪些、依据哪句原文；有进仓通知时不说成没有放。"""
    lead='没有放 SO、入仓单或 Booking Confirmation' if detail['absent'] else '进仓通知（SO）里没有'+'、'.join(detail['filled'])
    parts=[f"{note['label']}按 PL 上的“{note['text'].strip()}”填成 {note['value']}" for note in detail['notes']]
    named={note['label'] for note in detail['notes']}
    rest=[label for label in detail['filled'] if label not in named]
    if rest:parts.append('、'.join(rest)+'按 PL 填')
    return lead+('。'+'；'.join(parts)+'。待复核。' if parts else '。')
