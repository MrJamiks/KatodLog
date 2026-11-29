from katodlog.spool import analyze_spool

ZPL = ("^XA^CI28^FO20,20^A0N,30,30^FDACME^FS^FO20,60^FD2026-11-19 09:58:15^FS"
       "^FO20,100^FD202261119-04-23^FS^FO20,140^FD2726 kg^FS^FO20,180^FDCATH-2^FS^FDadmin^FS^XZ")


def test_zpl_in_raw_job():
    data = b"\x00\x01spool" + ZPL.encode("gbk") + b"\x00"
    t = "\n".join(analyze_spool(data))
    assert "ZPL" in t and "2026-11-19 09:58:15" in t and "202261119-04-23" in t and "admin" in t


def test_zpl_utf16_and_emf_detection():
    assert "ZPL" in "\n".join(analyze_spool(ZPL.encode("utf-16-le")))
    emf = b"\x01\x00\x00\x00" + b"\x00" * 36 + b" EMF" + b"\x00" * 20
    assert "EMF" in "\n".join(analyze_spool(emf))


def test_unknown_data():
    assert "не распознан" in "\n".join(analyze_spool(bytes(range(200))))
