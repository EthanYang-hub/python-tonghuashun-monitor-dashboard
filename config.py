import configparser

cfg = configparser.ConfigParser()
cfg.read('conf/cfg.ini', encoding='utf-8-sig')


def get_val(key):
    val=''
    try:
        val=cfg.get('DEFAULT', key)
    except Exception as e:
        print(e)
    return val


def set_val(key, val):
    cfg.set('DEFAULT', key, val)


def save_cfg():
    with open('conf/cfg.ini', 'w', encoding='utf-8-sig') as f:
        cfg.write(f)
