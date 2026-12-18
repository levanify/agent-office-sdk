export interface Language {
  readonly codes: readonly number[]
  readonly tag: string
  readonly months: readonly string[]
  readonly shortMonths: readonly string[]
  readonly days: readonly string[]
  readonly shortDays: readonly string[]
  readonly point: string
  readonly thousands: string
  readonly date: string
  readonly longDate: string
  readonly time: string
}
export const languages: readonly Language[] = [
  {
    codes: [0x409, 0x809, 0xc09, 0x1009, 0x1409, 0x4809], tag: 'en', point: '.', thousands: ',', date: 'm/d/yyyy', longDate: 'dddd, mmmm d, yyyy', time: 'h:mm:ss AM/PM',
    months: ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
    shortMonths: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
    days: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'], shortDays: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'],
  },
  {
    codes: [0x407, 0x807, 0xc07], tag: 'de', point: ',', thousands: '.', date: 'dd.mm.yyyy', longDate: 'dddd, d. mmmm yyyy', time: 'hh:mm:ss',
    months: ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'],
    shortMonths: ['Jan', 'Feb', 'Mrz', 'Apr', 'Mai', 'Jun', 'Jul', 'Aug', 'Sep', 'Okt', 'Nov', 'Dez'],
    days: ['Sonntag', 'Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag'], shortDays: ['So', 'Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa'],
  },
  {
    codes: [0x40c, 0x80c, 0xc0c, 0x100c], tag: 'fr', point: ',', thousands: '\u202f', date: 'dd/mm/yyyy', longDate: 'dddd d mmmm yyyy', time: 'hh:mm:ss',
    months: ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'],
    shortMonths: ['janv', 'févr', 'mars', 'avr', 'mai', 'juin', 'juil', 'août', 'sept', 'oct', 'nov', 'déc'],
    days: ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'], shortDays: ['dim', 'lun', 'mar', 'mer', 'jeu', 'ven', 'sam'],
  },
  {
    codes: [0x40a, 0xc0a, 0x80a], tag: 'es', point: ',', thousands: '.', date: 'dd/mm/yyyy', longDate: 'dddd, d" de "mmmm" de "yyyy', time: 'h:mm:ss',
    months: ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'],
    shortMonths: ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'],
    days: ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'], shortDays: ['dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'],
  },
  {
    codes: [0x410, 0x810], tag: 'it', point: ',', thousands: '.', date: 'dd/mm/yyyy', longDate: 'dddd d mmmm yyyy', time: 'hh:mm:ss',
    months: ['gennaio', 'febbraio', 'marzo', 'aprile', 'maggio', 'giugno', 'luglio', 'agosto', 'settembre', 'ottobre', 'novembre', 'dicembre'],
    shortMonths: ['gen', 'feb', 'mar', 'apr', 'mag', 'giu', 'lug', 'ago', 'set', 'ott', 'nov', 'dic'],
    days: ['domenica', 'lunedì', 'martedì', 'mercoledì', 'giovedì', 'venerdì', 'sabato'], shortDays: ['dom', 'lun', 'mar', 'mer', 'gio', 'ven', 'sab'],
  },
  {
    codes: [0x413, 0x813], tag: 'nl', point: ',', thousands: '.', date: 'd-m-yyyy', longDate: 'dddd d mmmm yyyy', time: 'hh:mm:ss',
    months: ['januari', 'februari', 'maart', 'april', 'mei', 'juni', 'juli', 'augustus', 'september', 'oktober', 'november', 'december'],
    shortMonths: ['jan', 'feb', 'mrt', 'apr', 'mei', 'jun', 'jul', 'aug', 'sep', 'okt', 'nov', 'dec'],
    days: ['zondag', 'maandag', 'dinsdag', 'woensdag', 'donderdag', 'vrijdag', 'zaterdag'], shortDays: ['zo', 'ma', 'di', 'wo', 'do', 'vr', 'za'],
  },
  {
    codes: [0x416, 0x816], tag: 'pt', point: ',', thousands: '.', date: 'dd/mm/yyyy', longDate: 'dddd, d" de "mmmm" de "yyyy', time: 'hh:mm:ss',
    months: ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'],
    shortMonths: ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'],
    days: ['domingo', 'segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira', 'sexta-feira', 'sábado'], shortDays: ['dom', 'seg', 'ter', 'qua', 'qui', 'sex', 'sáb'],
  },
  {
    codes: [0x411], tag: 'ja', point: '.', thousands: ',', date: 'yyyy/m/d', longDate: 'yyyy"年"m"月"d"日"', time: 'h:mm:ss',
    months: ['1月', '2月', '3月', '4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月'], shortMonths: ['1', '2', '3', '4', '5', '6', '7', '8', '9', '10', '11', '12'],
    days: ['日曜日', '月曜日', '火曜日', '水曜日', '木曜日', '金曜日', '土曜日'], shortDays: ['日', '月', '火', '水', '木', '金', '土'],
  },
  {
    codes: [0x804, 0x1004, 0x404, 0xc04], tag: 'zh', point: '.', thousands: ',', date: 'yyyy/m/d', longDate: 'yyyy"年"m"月"d"日"', time: 'h:mm:ss',
    months: ['一月', '二月', '三月', '四月', '五月', '六月', '七月', '八月', '九月', '十月', '十一月', '十二月'], shortMonths: ['1月', '2月', '3月', '4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月'],
    days: ['星期日', '星期一', '星期二', '星期三', '星期四', '星期五', '星期六'], shortDays: ['周日', '周一', '周二', '周三', '周四', '周五', '周六'],
  },
]
