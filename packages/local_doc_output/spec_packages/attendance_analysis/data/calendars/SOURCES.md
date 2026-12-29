# 国家放假与补班年度资料

本包离线提供2004—2026年安排，不要求处理历史考勤时联网或手填国家日历。每个年度JSON保留`source_url`、补充`source_urls`及来源版本；本年度年末受下一年度元旦安排影响时，同时列出下一年度通知。

2004—2025年的录入底稿来自MIT许可的[chinese-calendar固定版本](https://github.com/liriansu-opus/chinese-calendar/tree/54efbd4b6d8736bcb26bb88d3cd76ddc4c083e84)，仅提取日期常量，不增加运行依赖、不执行上游代码。出处、文件哈希和本地修正见PROVENANCE.json，许可全文见LICENSE.chinese-calendar.txt。2026.json沿用0.1.0受验年度资料，未改变。

官方依据优先于第三方录入底稿。本次核对的代表依据包括：

- [2004年度国家安排的深圳市政府公报转发](https://www.sz.gov.cn/zfgb/2004/gb371/content/post_5002319.html)。
- [2005年度国家安排的重庆市政府转发](https://slj.cq.gov.cn/zwgk_250/zfxxgkml/tzgg/200412/t20041229_2922877.html)。
- [2006年度通知的吉林省政府转发](https://xxgk.jl.gov.cn/szf/gkml/201812/t20181205_5350003.html)：明确2005年12月31日上班，补正上游该日遗漏。
- [2019年劳动节调整通知](https://app.www.gov.cn/govdata/gov/201903/22/436883/article.html)：采用调整后的安排，不保留失效的一天假期。
- [2020年春节延长通知](https://app.www.gov.cn/govdata/gov/202001/27/453442/article.html)：包含国家层面的延长；地方延迟复工不据此自动外推。
- [2024年度通知](https://app.www.gov.cn/govdata/gov/202310/25/508678/article.html)：除夕为鼓励另行安排休息，不擅自当作全国统一放假日。
- [2025年度通知的国家林草局转载](https://www.forestry.gov.cn/c/www/szxx/594663.jhtml)。

其余年度依据见各年度JSON链接。本次未声称逐份重新联网验读全部历史原文；通过全日期结构覆盖、固定来源对照及上述关键调整核验避免转录遗漏。新年度或正式更正须先核对官方通知、更新年度文件和回归，再按正常规格包更新交付。2004年以前及尚未加入的年度仍可输出明细，不能确定的考勤判定保持待核，不默认把普通周末当成已核实国家安排。

独立检查发现底稿中有24个假期内日期只有普通周末状态、缺少节名。本次按下列官方通知补齐14个完整放假/连休窗口：

- [2011年通知](https://www.sport.gov.cn/bgt/n4961/c644158/content.html)和[2012年通知](https://www.sport.gov.cn/bgt/n4962/c649711/content.html)：补齐端午假期中间日。
- [2014年通知](https://www.sport.gov.cn/bgt/n4961/c644255/content.html)：端午、中秋明确与周末连休。
- [2015年通知](https://www.nea.gov.cn/2015-01/08/c_133904166.htm)和[纪念日专项通知](https://www.ndrc.gov.cn/xxgk/zcfb/qt/201505/t20150513_967883.html)：补齐劳动节连休、端午至补休日之间及9月3—5日完整窗口。
- [2016年通知](https://www.nea.gov.cn/2015-12/11/c_134905936.htm)和[2017年通知](https://www.nea.gov.cn/2016-12/07/c_135887860.htm)：元旦、清明、劳动节明确连休范围。
- [2018年通知](https://app.www.gov.cn/govdata/gov/201711/30/415918/article.html)：元旦连及2017年12月末，端午、中秋与周末连休；2024年端午按上列2024通知同样处理。

节名表示通知中的放假窗口，不据此计算加班工资或认定每天都是法定节日当天。通知没有纳入的相邻普通周末不自动扩展。PROVENANCE.json逐项记录官方来源与补入日期；检查同时比对工作/休息状态和节名，不能仅以第三方常量一致证明官方完整性。

复现导入：使用固定PROVENANCE.json所列公开文件保存为upstream-constants.py、upstream-data.py、upstream-LICENSE、upstream-provenance.json；运行包外开发工具`tools/attendance_analysis/import_calendar_archive.py --source-directory <来源目录> --output-directory <年度目录>`。工具不联网，仅做AST常量解析及上述官方补正；不要以改变样例预期代替官方依据。
