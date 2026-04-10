def get_male_size(waist: int, height: int) -> int | None:
    table = {
        (26, 34): {(158, 162): 39, (163, 167): 40, (168, 171): 41, (172, 175): 42, (176, 180): 43, (181, 185): 44},
        (35, 40): {(160, 165): 40, (166, 170): 41, (171, 174): 42, (175, 179): 43, (180, 184): 44, (185, 190): 45},
        (41, 47): {(165, 170): 41, (171, 175): 42, (176, 180): 43, (181, 185): 44, (186, 192): 45},
    }
    return _lookup(table, waist, height)


def get_female_size(waist: int, height: int) -> int | None:
    table = {
        (27, 31): {(148, 152): 36, (153, 156): 37, (157, 160): 38, (161, 164): 39, (165, 168): 40, (169, 172): 41},
        (32, 36): {(150, 154): 37, (155, 158): 38, (159, 162): 39, (163, 166): 40, (167, 170): 41, (171, 175): 42},
        (37, 43): {(158, 163): 38, (164, 168): 39, (169, 173): 40, (174, 178): 41},
    }
    return _lookup(table, waist, height)


def get_t_shirt(waist: int, breast: int) -> str | None:
    table = {
        (25, 28): {(30, 34): "S",   (35, 38): "M"},
        (29, 31): {(34, 37): "M",   (38, 41): "L"},
        (32, 34): {(37, 40): "L",   (41, 44): "XL"},
        (35, 38): {(39, 43): "XL",  (44, 47): "2XL"},
        (39, 42): {(42, 46): "2XL", (47, 52): "3XL"},
        (43, 48): {(46, 51): "3XL", (52, 58): "4XL"},
    }
    return _lookup(table, waist, breast)


def _lookup(table: dict, outer: int, inner: int):
    for (o_lo, o_hi), inner_table in table.items():
        if o_lo <= outer <= o_hi:
            for (i_lo, i_hi), value in inner_table.items():
                if i_lo <= inner <= i_hi:
                    return value
    return None
