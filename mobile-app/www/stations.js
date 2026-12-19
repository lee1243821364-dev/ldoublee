/**
 * 站点固定清单与气象溯源配置（顺序与服务端 100% 一致，不可变更）
 */
(function (global) {
  'use strict';

  const SOAP_URL = 'http://211.142.110.42:9874/AirData.asmx';
  const SOAP_USER = 'comleader';
  const SOAP_PASS = '11';
  const SELF_MN = '853';
  const MIN_YEAR = 2019;
  const CACHE_SCHEMA_V = 2;

  // 通许县 11 个考核乡镇（固定顺序）
  const TONGXU_STATIONS = [
    { mn: '849', name: '通许竖岗镇',   short: '竖岗镇',   is_self: false },
    { mn: '850', name: '通许玉皇庙镇', short: '玉皇庙镇', is_self: false },
    { mn: '851', name: '通许四所楼镇', short: '四所楼镇', is_self: false },
    { mn: '852', name: '通许朱砂镇',   short: '朱砂镇',   is_self: false },
    { mn: '853', name: '通许长智镇',   short: '长智镇',   is_self: true  },
    { mn: '854', name: '通许冯庄乡',   short: '冯庄乡',   is_self: false },
    { mn: '855', name: '通许孙营乡',   short: '孙营乡',   is_self: false },
    { mn: '856', name: '通许大岗李乡', short: '大岗李乡', is_self: false },
    { mn: '857', name: '通许邸阁乡',   short: '邸阁乡',   is_self: false },
    { mn: '858', name: '通许练城乡',   short: '练城乡',   is_self: false },
    { mn: '859', name: '通许厉庄乡',   short: '厉庄乡',   is_self: false },
  ];

  // 周边及县城参照站点（不计入 11 乡镇均值与倒数排名）
  const REF_STATIONS = [
    { mn: '890', name: '通许县城关镇',   short: '通许城关镇', tag: '县城' },
    { mn: '951', name: '通许产业集聚区', short: '通许集聚区', tag: '本县园区' },
    { mn: '865', name: '祥符仇楼镇',     short: '祥符仇楼镇', tag: '正北接壤' },
    { mn: '846', name: '杞县高阳镇',     short: '杞县高阳镇', tag: '东北接壤' },
    { mn: '829', name: '杞县葛岗镇',     short: '杞县葛岗镇', tag: '正东接壤' },
    { mn: '845', name: '杞县沙沃乡',     short: '杞县沙沃乡', tag: '东南接壤' },
  ];

  const COUNTY_TOWN_PARK_MNS = new Set(['892', '893', '954', '950', '952', '953', '935', '936', '955']);

  const STAT_MAP = {
    H: '有效数据不足',
    BB: '连接不良',
    B: '运行不良',
    W: '等待数据恢复',
    HSp: '数据超上限',
    LSP: '数据超下限',
    PS: '跨度检查',
    PZ: '零点检查',
    AS: '精度检查',
    CZ: '零点校准',
    RM: '审核无效',
  };

  const UPWIND_MAP = {
    '北风':   [{ mn: '865', name: '祥符仇楼镇', dir: '正北' }],
    '东北风': [{ mn: '846', name: '杞县高阳镇', dir: '东北' }, { mn: '850', name: '通许玉皇庙镇', dir: '东北' }],
    '东风':   [{ mn: '829', name: '杞县葛岗镇', dir: '正东' }],
    '东南风': [{ mn: '851', name: '通许四所楼镇', dir: '东南' }, { mn: '845', name: '杞县沙沃乡', dir: '东南' }],
    '南风':   [{ mn: '858', name: '通许练城乡', dir: '正南' }],
    '西南风': [{ mn: '859', name: '通许厉庄乡', dir: '西南' }],
    '西风':   [{ mn: '857', name: '通许邸阁乡', dir: '偏西' }, { mn: '856', name: '通许大岗李乡', dir: '偏西' }, { mn: '855', name: '通许孙营乡', dir: '偏西' }],
    '西北风': [{ mn: '852', name: '通许朱砂镇', dir: '西北' }, { mn: '890', name: '通许县城关镇', dir: '西北' }],
  };

  const SURROUND_COMPASS = [
    { dir: '正北',   mn: '865', name: '祥符仇楼镇' },
    { dir: '东北',   mn: '846', name: '杞县高阳镇' },
    { dir: '正东',   mn: '829', name: '杞县葛岗镇' },
    { dir: '东南',   mn: '851', name: '通许四所楼镇' },
    { dir: '东南远', mn: '845', name: '杞县沙沃乡' },
    { dir: '正南',   mn: '858', name: '通许练城乡' },
    { dir: '西南',   mn: '859', name: '通许厉庄乡' },
    { dir: '西北',   mn: '852', name: '通许朱砂镇' },
    { dir: '县城',   mn: '890', name: '通许县城关镇' },
    { dir: '园区',   mn: '951', name: '通许产业集聚区' },
  ];

  // 开封市 71 个乡镇固定顺序（不可变更）
  const ALL_STATIONS = [
    // 杞县 (21)
    { mn: '827', county: '杞县', name: '杞县城郊乡' },
    { mn: '828', county: '杞县', name: '杞县五里河镇' },
    { mn: '829', county: '杞县', name: '杞县葛岗镇' },
    { mn: '830', county: '杞县', name: '杞县平城乡' },
    { mn: '831', county: '杞县', name: '杞县泥沟乡' },
    { mn: '832', county: '杞县', name: '杞县阳堌镇' },
    { mn: '833', county: '杞县', name: '杞县西寨乡' },
    { mn: '834', county: '杞县', name: '杞县柿园乡' },
    { mn: '835', county: '杞县', name: '杞县裴村店乡' },
    { mn: '836', county: '杞县', name: '杞县邢口镇' },
    { mn: '837', county: '杞县', name: '杞县付集镇' },
    { mn: '838', county: '杞县', name: '杞县宗店乡' },
    { mn: '839', county: '杞县', name: '杞县板木乡' },
    { mn: '840', county: '杞县', name: '杞县竹林乡' },
    { mn: '841', county: '杞县', name: '杞县圉镇镇' },
    { mn: '842', county: '杞县', name: '杞县官庄乡' },
    { mn: '843', county: '杞县', name: '杞县湖岗乡' },
    { mn: '844', county: '杞县', name: '杞县苏木乡' },
    { mn: '845', county: '杞县', name: '杞县沙沃乡' },
    { mn: '846', county: '杞县', name: '杞县高阳镇' },
    { mn: '847', county: '杞县', name: '杞县西寨林场' },
    // 通许 (11)
    { mn: '849', county: '通许县', name: '通许竖岗镇' },
    { mn: '850', county: '通许县', name: '通许玉皇庙镇' },
    { mn: '851', county: '通许县', name: '通许四所楼镇' },
    { mn: '852', county: '通许县', name: '通许朱砂镇' },
    { mn: '853', county: '通许县', name: '通许长智镇' },
    { mn: '854', county: '通许县', name: '通许冯庄乡' },
    { mn: '855', county: '通许县', name: '通许孙营乡' },
    { mn: '856', county: '通许县', name: '通许大岗李乡' },
    { mn: '857', county: '通许县', name: '通许邸阁乡' },
    { mn: '858', county: '通许县', name: '通许练城乡' },
    { mn: '859', county: '通许县', name: '通许厉庄乡' },
    // 尉氏 (12)
    { mn: '811', county: '尉氏县', name: '尉氏朱曲镇' },
    { mn: '812', county: '尉氏县', name: '尉氏张市镇' },
    { mn: '813', county: '尉氏县', name: '尉氏庄头镇' },
    { mn: '814', county: '尉氏县', name: '尉氏永兴镇' },
    { mn: '816', county: '尉氏县', name: '尉氏十八里镇' },
    { mn: '817', county: '尉氏县', name: '尉氏水坡镇' },
    { mn: '818', county: '尉氏县', name: '尉氏蔡庄镇' },
    { mn: '822', county: '尉氏县', name: '尉氏南曹乡' },
    { mn: '823', county: '尉氏县', name: '尉氏小陈乡' },
    { mn: '824', county: '尉氏县', name: '尉氏门楼任乡' },
    { mn: '825', county: '尉氏县', name: '尉氏大桥乡' },
    { mn: '891', county: '尉氏县', name: '尉氏县邢庄乡' },
    // 祥符 (14)
    { mn: '862', county: '祥符区', name: '祥符朱仙镇' },
    { mn: '863', county: '祥符区', name: '祥符半坡店乡' },
    { mn: '864', county: '祥符区', name: '祥符陈留镇' },
    { mn: '865', county: '祥符区', name: '祥符仇楼镇' },
    { mn: '866', county: '祥符区', name: '祥符八里湾镇' },
    { mn: '867', county: '祥符区', name: '祥符罗王乡' },
    { mn: '868', county: '祥符区', name: '祥符刘店镇' },
    { mn: '869', county: '祥符区', name: '祥符袁坊乡' },
    { mn: '870', county: '祥符区', name: '祥符杜良乡' },
    { mn: '871', county: '祥符区', name: '祥符曲兴镇' },
    { mn: '872', county: '祥符区', name: '祥符兴隆乡' },
    { mn: '873', county: '祥符区', name: '祥符万隆乡' },
    { mn: '874', county: '祥符区', name: '祥符范村乡' },
    { mn: '875', county: '祥符区', name: '祥符西姜寨乡' },
    // 兰考 (13)
    { mn: '880', county: '兰考县', name: '兰考南彰镇' },
    { mn: '887', county: '兰考县', name: '兰考许河乡' },
    { mn: '876', county: '兰考县', name: '兰考堌阳镇' },
    { mn: '888', county: '兰考县', name: '兰考仪封乡' },
    { mn: '878', county: '兰考县', name: '兰考谷营镇' },
    { mn: '877', county: '兰考县', name: '兰考红庙镇' },
    { mn: '885', county: '兰考县', name: '兰考孟寨乡' },
    { mn: '879', county: '兰考县', name: '兰考考城镇' },
    { mn: '883', county: '兰考县', name: '兰考三义寨乡' },
    { mn: '881', county: '兰考县', name: '兰考小宋乡' },
    { mn: '882', county: '兰考县', name: '兰考坝头乡' },
    { mn: '886', county: '兰考县', name: '兰考闫楼乡' },
    { mn: '884', county: '兰考县', name: '兰考葡萄架乡' },
  ];

  if (ALL_STATIONS.length !== 71) {
    throw new Error('ALL_STATIONS count must be exactly 71');
  }

  global.AirConfig = {
    SOAP_URL,
    SOAP_USER,
    SOAP_PASS,
    SELF_MN,
    MIN_YEAR,
    CACHE_SCHEMA_V,
    TONGXU_STATIONS,
    REF_STATIONS,
    TONGXU_11_MNS: new Set(TONGXU_STATIONS.map(s => s.mn)),
    REF_MNS: new Set(REF_STATIONS.map(s => s.mn)),
    COUNTY_TOWN_PARK_MNS,
    STAT_MAP,
    UPWIND_MAP,
    SURROUND_COMPASS,
    ALL_STATIONS,
  };
})(window);
