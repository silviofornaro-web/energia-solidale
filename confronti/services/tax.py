from .utils import (
    ACCESSORY_SERVICES_VAT_RATES,
    EE_EXCISE_RATE,
    EE_RESIDENTIAL_EXEMPT_KWH_PER_MONTH,
    GAS_EXCISE_BRACKETS,
    GAS_REGIONAL_ADDITIONAL_MIN_RATES,
    GAS_VAT_REDUCED_ANNUAL_THRESHOLD,
    accessory_services_vat_rate,
    annual_progressive_tax_for_period,
    comparison_subtotal,
    normalize_accessory_services_vat_label,
    normalize_primary_home,
    normalize_region,
    optional_tax_value,
    tax_incidence_ratio,
)


def bill_tax_detail_from_data(data):
    """Ripartizione fiscale reale letta dalla bolletta, se disponibile.

    Accise e addizionale regionale dipendono solo da consumo e regione: sono
    quindi identiche per bolletta e offerte. La IVA, che dipende dall'imponibile,
    viene invece ricalcolata colonna per colonna. Se i tre valori non sono
    presenti o non tornano al totale 'Accise e IVA', si usa il modello di
    calcolo (comportamento storico) e la funzione restituisce None.
    """
    accise = optional_tax_value(data.get("b_accise"))
    regional = optional_tax_value(data.get("b_addizionale_regionale"))
    iva = optional_tax_value(data.get("b_iva"))
    if accise is None or regional is None or iva is None:
        return None
    total = float(data.get("b_accise_iva") or 0.0)
    if accise < 0 or regional < 0 or iva < 0:
        return None
    if total <= 0 or abs(accise + regional + iva - total) > 0.05:
        return None
    return {
        "accise": accise,
        "addizionale_regionale": regional,
        "iva": iva,
        "accise_iva": total,
    }


def _vat_from_tax_components(data, vals, commodity, excise, regional):
    """IVA sull'imponibile della singola colonna, date accise e addizionale.

    Usata sia dal calcolo stimato sia dalla ripartizione reale: in quest'ultimo
    caso excise/regional sono i valori esatti della bolletta invece delle
    aliquote forfettarie del modello.
    """
    accessory_rate = accessory_services_vat_rate(data.get("servizi_accessori_iva"))
    accessory_services = float(vals.get("servizi_accessori", 0.0))
    accessory_vat = accessory_services * accessory_rate
    social_bonus = float(vals.get("bonus_sociale", 0.0))

    if commodity == "EE":
        residential = data.get("segmento") == "RESIDENZIALE"
        primary_home = normalize_primary_home(data.get("tax_primary_home")) == "SI"
        vat_rate = 0.10 if residential and primary_home else 0.22
        taxable_supply_subtotal = comparison_subtotal(vals, commodity) - accessory_services - social_bonus
        return (taxable_supply_subtotal + excise) * vat_rate + accessory_vat

    annual_consumption = max(0.0, float(data.get("tax_annual_consumption", 0.0)))
    variable_base = (
        float(vals["vendita_consumo"])
        + float(vals["rete_consumi"])
        + float(vals["sconti"])
        + excise
        + regional
    )
    fixed_base = (
        float(vals["vendita_fissa"])
        + float(vals.get("vendita_extra", 0.0))
        + float(vals["rete_fissa"])
        + float(vals["ricalcoli"])
        + float(vals["arrotondamenti"])
    )
    reduced_ratio = min(annual_consumption, GAS_VAT_REDUCED_ANNUAL_THRESHOLD) / annual_consumption if annual_consumption else 0.0
    reduced_ratio = min(max(reduced_ratio, 0.0), 1.0)
    return (
        (variable_base * reduced_ratio * 0.10)
        + (variable_base * (1.0 - reduced_ratio) * 0.22)
        + (fixed_base * 0.22)
        + accessory_vat
    )


def _gas_excise_and_regional(data, period_consumption):
    excise = annual_progressive_tax_for_period(
        period_consumption,
        max(0.0, float(data.get("tax_annual_consumption", 0.0))),
        GAS_EXCISE_BRACKETS,
    )
    regional = period_consumption * float(
        GAS_REGIONAL_ADDITIONAL_MIN_RATES[normalize_region(data.get("tax_region"))]
    )
    return excise, regional


def calculate_tax_breakdown(data, calc, vals, commodity):
    """Calcolo fiscale stimato (quando la bolletta non fornisce il dettaglio)."""
    period_consumption = max(0.0, float(data.get("consumo", 0.0)))

    if commodity == "EE":
        power_kw = max(0.0, float(data.get("tax_power_kw", 0.0)))
        residential = data.get("segmento") == "RESIDENZIALE"
        primary_home = normalize_primary_home(data.get("tax_primary_home")) == "SI"
        exempt_kwh = EE_RESIDENTIAL_EXEMPT_KWH_PER_MONTH * float(calc.get("billing_months", 1))
        if residential and primary_home and power_kw <= 3.0:
            taxable_kwh = max(0.0, period_consumption - exempt_kwh)
        else:
            taxable_kwh = period_consumption
        excise = taxable_kwh * EE_EXCISE_RATE
        vat = _vat_from_tax_components(data, vals, commodity, excise, 0.0)
        return {
            "accise": excise,
            "addizionale_regionale": 0.0,
            "iva": vat,
            "accise_iva": excise + vat,
        }

    excise, regional = _gas_excise_and_regional(data, period_consumption)
    vat = _vat_from_tax_components(data, vals, commodity, excise, regional)
    return {
        "accise": excise,
        "addizionale_regionale": regional,
        "iva": vat,
        "accise_iva": excise + regional + vat,
    }


def calculate_tax_breakdown_with_bill_detail(data, calc, vals, commodity, detail):
    """Accise e addizionale reali (uguali per tutte le colonne), IVA ricalcolata.

    Accise e addizionale regionale non dipendono dall'offerta: applicarle con
    regole diverse a bolletta e offerte falserebbe il confronto. Si ricalcola
    solo l'IVA, che varia con l'imponibile di ciascuna colonna.
    """
    accise = float(detail["accise"])
    regional = float(detail["addizionale_regionale"])
    iva = _vat_from_tax_components(data, vals, commodity, accise, regional)
    return {
        "accise": accise,
        "addizionale_regionale": regional,
        "iva": iva,
        "accise_iva": accise + regional + iva,
    }


def calculate_accise_iva(data, calc, vals, commodity):
    return calculate_tax_breakdown(data, calc, vals, commodity)["accise_iva"]


def bill_tax_incidence_ratio(vals, commodity):
    subtotal = comparison_subtotal(vals, commodity)
    return tax_incidence_ratio(vals.get("accise_iva", 0.0), subtotal)


def cap_tax_breakdown_to_bill_incidence(tax, vals, commodity, bill_ratio):
    """Tetto (solo verso il basso) sull'incidenza fiscale delle offerte."""
    if bill_ratio is None:
        return tax
    subtotal = comparison_subtotal(vals, commodity)
    current_total = max(0.0, float(tax.get("accise_iva", 0.0)))
    capped_total = max(0.0, float(bill_ratio)) * max(0.0, subtotal)
    if subtotal <= 0 or current_total <= 0 or current_total <= capped_total:
        return tax
    scale = capped_total / current_total
    accise = float(tax.get("accise", 0.0)) * scale
    regional = float(tax.get("addizionale_regionale", 0.0)) * scale
    iva = float(tax.get("iva", 0.0)) * scale
    return {
        "accise": accise,
        "addizionale_regionale": regional,
        "iva": iva,
        "accise_iva": accise + regional + iva,
    }
