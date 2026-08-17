# gnucashxml.py --- Parse GnuCash XML files (adjusted version with price support)

# Copyright (C) 2012 Jorgen Schaefer <forcer@forcix.cx>
# 2025 - V2.0 Mauro Leiva. Modified to include pricing information and other adjustments.
#
# This program is free software; you can redistribute it and/or
# modify it under the terms of the GNU General Public License
# as published by the Free Software Foundation; either version 3
# of the License, or (at your option) any later version.

import decimal
import gzip
import bisect
import pandas as pd
import warnings
from datetime import date, datetime
from decimal import Decimal
from dateutil.parser import parse as parse_date
from xml.etree import ElementTree
from collections import defaultdict



__version__ = "2.0"

# GnuCash XML namespaces
NS = {
    'gnc': 'http://www.gnucash.org/XML/gnc',
    "book": "http://www.gnucash.org/XML/book",
    'act': 'http://www.gnucash.org/XML/act',
    'cmdty': 'http://www.gnucash.org/XML/cmdty',
    'price': 'http://www.gnucash.org/XML/price',
    'slot': 'http://www.gnucash.org/XML/slot',
    'split': 'http://www.gnucash.org/XML/split',
    'sx': 'http://www.gnucash.org/XML/sx',
    'trn': 'http://www.gnucash.org/XML/trn',
    'ts': 'http://www.gnucash.org/XML/ts',
    'bgt': 'http://www.gnucash.org/XML/bgt'
}

# --- Basic Models (Account, Commodity, Transaction, Split...) ---

class Book(object):
    """
    A book is the main container for GnuCash data.
    Also holds the price list (book.prices) and a sorted index for fast lookups.
    """
    def __init__(self, guid, transactions=None, root_account=None,
                 commodities=None, slots=None):
        self.guid = guid
        self.transactions = transactions or []
        self.root_account = root_account
        self.commodities = commodities or []
        self.slots = slots or {}
        self.prices = []  # <-- Prices list objects
        self.prices_index = defaultdict(list)  # Index for speed search: commodity_id -> list of (date, price) sorted by date 

    def __repr__(self):
        return "<Book {}>".format(self.guid)

    def __enter__(self):
        # print(f'Entering into the context of the book: {self.guid}')
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        # print(f'Exiting the context of the book: {self.guid}')
        if exc_type:
            print(f'An exception occurred: {exc_val}')
        return False

    def walk(self):
        # Traverse all accounts sorted by fullname
        # excluding Root Account
        # Order once to better performance.
        all_accounts = []
        for account, children, splits in self.root_account.walk():
            if account.name != "Root Account":
                all_accounts.append((account, children, splits))
        all_accounts.sort(key=lambda x: x[0].fullname())
        for account, children, splits in all_accounts:
            yield (account, children, splits)

    def find_account(self, name):
        for account, children, splits in self.root_account.walk():
            if account.name == name:
                return account

    # ---------------- Prices: public API ----------------
    def get_prices(self, commodity_id=None):
        """
        Return the price list for a commodity_id (e.g. 'ALUA') ordered by date asc.
        Original code:
            matches = [p for p in self.prices if p.commodity == commodity_id]
            return sorted(matches, key=lambda p: p.date)
        """
        if commodity_id:
            # Single commodity — already sorted by date in the index
            return [p for _, p in self.prices_index.get(commodity_id, [])]
        else:
            # All commodities — sorted by commodity name, then by date
            result = []
            for comm_id in sorted(self.prices_index.keys()):
                result.extend(p for _, p in self.prices_index[comm_id])
            return result


    def get_price_at_date(self, commodity_id, target_date):
        """
        Finds the latest price <= target_date using O(log N) binary search.
        Returns None (not pd.NA) when no price is found, so callers can use a plain
        "is not None" check instead of relying on hasattr()/pd.NA truthiness quirks.
        """
        prices_list = self.prices_index.get(commodity_id)
        
        if not prices_list:
            return None
        
        # Efficient binary search using the 'key' argument (Python 3.10+)
        # This finds the position where 'target_date' would be inserted 
        # to maintain order after existing equal dates.
        idx = bisect.bisect_right(prices_list, target_date, key=lambda x: x[0])
        
        if idx == 0:
            # target_date is older than the oldest price available
            return prices_list[0][1]
        
        # idx - 1 is the position of the most recent price that is <= target_date
        return prices_list[idx - 1][1]  


class Commodity(object):
    """
    A commodity is something that's stored in GNU Cash accounts.
    Consists of a name (or id) and a space (namespace).
    """

    def __init__(self, name, space=None, fraction=None):
        self.name = name
        self.space = space
        self.fraction = fraction

    def __str__(self):
        return self.name

    def __repr__(self):
        return "<Commodity {}:{}:{}>".format(self.space, self.name, self.fraction)


class Account(object):
    """
    An account is part of a tree structure of accounts and contains splits.
    """
    def __init__(self, name, guid, actype, parent=None,
                 commodity=None, commodity_scu=None,
                 description=None, slots=None):
        self.name = name
        self.guid = guid
        self.actype = actype
        self.description = description
        self.parent = parent
        self.children = []
        self.commodity = commodity
        self.commodity_scu = commodity_scu
        self.splits = []
        self.slots = slots or {}
        self._fullname_cache = None

    def fullname(self):
        if self._fullname_cache is not None:
            return self._fullname_cache
        if self.parent:
            pfn = self.parent.fullname()
            if pfn:
                result = '{}:{}'.format(pfn, self.name)
            else:
                result = self.name
        else:
            result = ''
        self._fullname_cache = result
        return result

    def __repr__(self):
        return "<Account '{}' {}...>".format(self.name, self.guid[:10])

    def walk(self):
        accounts = [self]
        while accounts:
            acc, accounts = accounts[0], accounts[1:]
            yield (acc, acc.children, acc.splits)
            accounts.extend(acc.children)

    def find_account(self, name):
        for account, children, splits in self.walk():
            if account.name == name:
                return account

    def get_all_splits(self):
        split_list = []
        for account, children, splits in self.walk():
            split_list.extend(splits)
        return sorted(split_list)


class Transaction(object):
    """
    A transaction is a balanced group of splits.
    """

    def __init__(self, guid=None, currency=None, 
                 date=None, num=None, date_entered=None,
                 description=None, splits=None,
                 slots=None):
        self.guid = guid
        self.currency = currency
        self.date = date
        self.num = num
        self.date_entered = date_entered
        self.description = description
        self.splits = splits or []
        self.slots = slots or {}

    def __repr__(self):
        return "<Transaction on {} '{}' {}...>".format(self.date, self.description, self.guid[:6])

    def __lt__(self, other):
        if isinstance(other, Transaction):
            return self.date < other.date
        else:
            return NotImplemented


class Split(object):
    """
    A split is one entry in a transaction.
    """

    def __init__(self, guid=None, memo=None,
                 reconciled_state=None, reconcile_date=None, action=None, value=None,
                 quantity=None, account=None, transaction=None,
                 slots=None):
        self.guid = guid
        self.reconciled_state = reconciled_state
        self.reconcile_date = reconcile_date
        self.action = action
        self.value = value
        self.quantity = quantity
        self.account = account
        self.transaction = transaction
        self.memo = memo
        self.slots = slots

    def __repr__(self):
        return "<Split {} '{}' {} {} {}...>".format(self.transaction.date, 
            self.transaction.description, 
            self.transaction.currency,
            self.value, 
            self.guid[:6])

    def __lt__(self, other):
        if isinstance(other, Split):
            return self.transaction < other.transaction
        else:
            return NotImplemented

# ----------------- NEW: Class Price -----------------
class Price(object):
    """
    Represents a price entry read from a <price> element in the XML.
    Attributes:
        commodity : commodity id (e.g. 'ALUA')
        currency  : currency id  (e.g. 'ARS')
        date      : datetime.date
        value     : Decimal
        fraction  : raw fraction string 'num/den'
        source    : optional metadata
        type      : optional metadata
    """
    def __init__(self, commodity, currency, date, value, fraction, source=None, ptype=None):
        self.commodity = commodity
        self.currency = currency
        self.date = date
        self.value = value
        self.fraction = fraction
        self.source = source
        self.type = ptype

    def __repr__(self):
        return f"<Price {self.commodity} / {self.currency} {self.value} / {self.date}>"


##################################################################
# XML file parsing

def from_filename(filename):
    """Parse a GNU Cash file and return a Book object."""
    try:
        with gzip.open(filename, "rb") as f:
            return parse(f)
    except OSError:
        with open(filename, "rb") as f:
            return parse(f)


def parse(fobj):
    """Parse GNU Cash XML data from a file object and return a Book object."""
    tree = ElementTree.parse(fobj)
    root = tree.getroot()
    if root.tag != 'gnc-v2':
        raise ValueError("File stream was not a valid GNU Cash v2 XML file")
    return _book_from_tree(root.find("gnc:book", namespaces=NS))


def _book_from_tree(tree):

    guid_elem = tree.find("book:id", namespaces=NS)
    guid = guid_elem.text if guid_elem is not None else None

    # --- Commodities ---
    commodities = []
    commoditydict = {}
    for child in tree.findall("gnc:commodity", namespaces=NS):
        comm = _commodity_from_tree(child)
        commodities.append(comm)
        commoditydict[(comm.space, comm.name)] = comm

    # --- Accounts ---
    root_account = None
    accountdict = {}
    parentdict = {}
    for child in tree.findall("gnc:account", namespaces=NS):
        parent_guid, acc = _account_from_tree(child, commoditydict)
        if acc.actype == "ROOT":
            root_account = acc
        accountdict[acc.guid] = acc
        parentdict[acc.guid] = parent_guid

    # Rebuild order tree
    for acc in accountdict.values():
        if acc.parent is None and acc.actype != "ROOT":
            parent = accountdict.get(parentdict[acc.guid])
            if parent:
                acc.parent = parent
                parent.children.append(acc)

    # Sort children 
    for acc in accountdict.values():
        acc.children.sort(key=lambda child: child.name)

    # --- Transactions ---
    transactions = [
        _transaction_from_tree(child, accountdict, commoditydict)
        for child in tree.findall("gnc:transaction", namespaces=NS)
    ]

    # --- Slots ---
    slots_elem = tree.find("book:slots", namespaces=NS)
    slots = _slots_from_tree(slots_elem) if slots_elem is not None else None

    # --- Prices (gnc:pricedb -> <price> ...) ---
    prices = []
    pricedb = tree.find("gnc:pricedb", namespaces=NS)  # Prices Database
    if pricedb is not None:
        # Each <price> in pricedb
        for p in pricedb.findall("price", namespaces=NS):
            try:
                # commodity id (e.g. ALUA)
                comm_id_elem = p.find("price:commodity/cmdty:id", NS)
                commodity_id = comm_id_elem.text if comm_id_elem is not None else None
                # currency id (e.g. ARS)
                curr_id_elem = p.find("price:currency/cmdty:id", NS)
                currency_id = curr_id_elem.text if curr_id_elem is not None else None
                # date
                date_elem = p.find("price:time/ts:date", NS)
                if date_elem is None or commodity_id is None:
                    continue
                # parse a datetime -> date
                parsed_dt = parse_date(date_elem.text)
                date_obj = parsed_dt.date() if isinstance(parsed_dt, datetime) else parsed_dt

                # Fractional value
                val_elem = p.find("price:value", NS)
                if val_elem is None or not val_elem.text:
                    # Try to find attributes 'num' 'denom' if they exist (for robustness)
                    # but normally your XML has the text 'num/den'
                    fraction_text = None
                    # Try to find the 'num' and 'denom' attributes in the complete element:
                    # (not very common, but for robustness)
                    raw = ElementTree.tostring(p, encoding='utf-8', method='xml').decode('utf-8')
                    fraction_text = "0/1"
                else:
                    fraction_text = val_elem.text.strip()

                # Calculate Decimal
                try:
                    if '/' in fraction_text:
                        num_s, den_s = fraction_text.split('/')
                        val_dec = Decimal(num_s) / Decimal(den_s)
                    else:
                        val_dec = Decimal(fraction_text)
                except Exception:
                    warnings.warn(f"Could not parse price value '{fraction_text}' for commodity {commodity_id}; using 0.")
                    val_dec = Decimal("0")

                # source and type (optional metadata)
                source_elem = p.find("price:source", NS)
                type_elem = p.find("price:type", NS)

                price_obj = Price(
                    commodity=commodity_id,
                    currency=currency_id,
                    date=date_obj,
                    value=val_dec,
                    fraction=fraction_text,
                    source=source_elem.text if source_elem is not None else None,
                    ptype=type_elem.text if type_elem is not None else None
                )

                prices.append(price_obj)
            except Exception as e:
                # Ignore an entry price unformated or with missing fields
                raw_snippet = ElementTree.tostring(p, encoding="unicode")[:200]
                warnings.warn(f"Skipping malformed <price> entry: {e} | XML: {raw_snippet}")
                continue

    # Build Book
    book = Book(
        guid=guid,
        transactions=transactions,
        root_account=root_account,
        commodities=commodities,
        slots=slots,
    )

    # Assign prices list and build index for fast search
    book.prices = prices
    
    # Complete index organized by commodity_id
    for p in prices:
        book.prices_index[p.commodity].append((p.date, p)) 
    
    # Order each list by date to enable binary search
    for comm_id in book.prices_index:
        book.prices_index[comm_id].sort(key=lambda x: x[0])

    return book


# Implemented:
# - cmdty:id
# - cmdty:space
def _commodity_from_tree(tree):
    name = tree.find("cmdty:id", namespaces=NS).text
    space = tree.find("cmdty:space", namespaces=NS).text
    fraction_txt = tree.find("cmdty:fraction", namespaces=NS)
    fraction = int(fraction_txt.text) if fraction_txt is not None else 1
    return Commodity(name=name, space=space, fraction=fraction)


def _account_from_tree(tree, commoditydict):
    name = tree.find('act:name', NS).text
    guid = tree.find('act:id', NS).text
    actype = tree.find('act:type', NS).text

    description = tree.find('act:description', NS)
    if description is not None:
        description = description.text

    slots = _slots_from_tree(tree.find('act:slots', NS))

    if actype == 'ROOT':
        parent_guid = None
        commodity = None
        commodity_scu = None
    else:
        parent_guid = tree.find('act:parent', NS).text
        commodity_space = tree.find('act:commodity/cmdty:space', NS).text
        commodity_name = tree.find('act:commodity/cmdty:id', NS).text
        commodity_scu = tree.find('act:commodity-scu', NS).text
        commodity = commoditydict[(commodity_space, commodity_name)]

    return parent_guid, Account(
        name=name,
        description=description,
        guid=guid,
        actype=actype,
        commodity=commodity,
        commodity_scu=commodity_scu,
        slots=slots
    )


def _transaction_from_tree(tree, accountdict, commoditydict):
    guid = tree.find('trn:id', NS).text
    currency_space = tree.find('trn:currency/cmdty:space', NS).text
    currency_name = tree.find('trn:currency/cmdty:id', NS).text
    currency = commoditydict[(currency_space, currency_name)]
    date = parse_date(tree.find('trn:date-posted/ts:date', NS).text)
    date_entered = parse_date(tree.find('trn:date-entered/ts:date', NS).text)
    description = tree.find('trn:description', NS).text

    num_element = tree.find('trn:num', NS)
    num = num_element.text if num_element is not None else None

    slots = _slots_from_tree(tree.find('trn:slots', NS))

    transaction = Transaction(
        guid=guid,
        currency=currency,
        date=date,
        num=num,
        date_entered=date_entered,
        description=description,
        slots=slots
    )

    for subtree in tree.findall('trn:splits/trn:split', NS):
        split = _split_from_tree(subtree, accountdict, transaction)
        transaction.splits.append(split)

    return transaction


def _split_from_tree(tree, accountdict, transaction):

    guid = tree.find('split:id', NS).text

    memo_element = tree.find('split:memo', NS)
    memo = memo_element.text if memo_element is not None else None

    reconciled_state = tree.find('split:reconciled-state', NS).text

    reconcile_date_element = tree.find('split:reconcile-date/ts:date', NS)
    reconcile_date = parse_date(reconcile_date_element.text) if reconcile_date_element is not None else None
    action_element = tree.find('split:action', NS)
    action = action_element.text if action_element is not None else None  
    value = _parse_number(tree.find('split:value', NS).text)
    quantity = _parse_number(tree.find('split:quantity', NS).text)
    account_guid = tree.find('split:account', NS).text
    account = accountdict[account_guid]

    slots = _slots_from_tree(tree.find('split:slots', NS))

    split = Split(
        guid=guid,
        memo=memo,
        reconciled_state=reconciled_state,
        reconcile_date=reconcile_date,
        action= action,
        value=value,
        quantity=quantity,
        account=account,
        transaction=transaction,
        slots=slots
    )

    account.splits.append(split)
    return split


def _slots_from_tree(tree):
    if tree is None:
        return {}

    slots = {}

    for elt in tree.findall("slot"):
        key = elt.find('slot:key', NS).text
        value = elt.find('slot:value', NS)
        type_ = value.get('type', 'string')

        if type_ in ('integer', 'double'):
            slots[key] = int(value.text)
        elif type_ == 'numeric':
            slots[key] = _parse_number(value.text)
        elif type_ in ('string', 'guid'):
            slots[key] = value.text
        elif type_ == 'gdate':
            slots[key] = parse_date(value.find("gdate").text)
        elif type_ == 'timespec':
            slots[key] = parse_date(value.find('ts:date', NS).text)
        elif type_ == 'frame':
            slots[key] = _slots_from_tree(value)
        else:
            raise RuntimeError("Unknown slot type {}".format(type_))

    return slots


def _parse_number(numstring):
    num, denum = numstring.split("/")
    return decimal.Decimal(num) / decimal.Decimal(denum)


