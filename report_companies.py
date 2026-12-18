"""Названия и порядок баз в окне, заданиях 1С и готовых книгах."""

ALPHA = "Alpha"
BETA = "Beta"
GAMMA = "Gamma"
COMPANIES = (ALPHA, BETA, GAMMA)


def selected_companies(names) -> tuple[str, ...]:
    if not isinstance(names, (list, tuple)) or not names:
        raise ValueError("Выберите хотя бы одну базу для выгрузки.")
    selected = tuple(name for name in COMPANIES if name in names)
    if len(selected) != len(names):
        raise ValueError("В списке баз есть неизвестная или повторяющаяся база.")
    return selected
