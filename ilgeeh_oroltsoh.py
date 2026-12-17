"""Зөвхөн оролцох ("Орох эсэх" = 1) хүмүүст урилга илгээх.

  python ilgeeh_oroltsoh.py           жагсаалтыг харах (юу ч илгээхгүй)
  python ilgeeh_oroltsoh.py --test    өөр рүүгээ туршиж илгээх
  python ilgeeh_oroltsoh.py --send    оролцох хүмүүст илгээх

0 гэж тэмдэглэсэн хүмүүс алгасагдана. Илгээсэн хүмүүс ilgeesen.csv-д бичигдэх тул
дараа нь ilgeeh.py-г ажиллуулахад тэдэнд давхар очихгүй.
"""
import sys

import ilgeeh

if __name__ == "__main__":
    if "--attending" not in sys.argv:
        sys.argv.append("--attending")
    ilgeeh.main()
