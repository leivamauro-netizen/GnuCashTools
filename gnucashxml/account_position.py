# =================================================================================================
# account_position.py
# -------------------------------------------------------------------------------------------------
# Calculate account positions and related financial metrics for GnuCash accounts at specific dates.
# Valid for account types, with special handling for mutual funds to compute cost basis and gains.
# Includes automatic export of transaction splits.
#
#    Environment:
#        - Cross-platform (Windows, Linux, macOS)
#        - Python 3.10+
#        - GnuCash 5.10+
# =================================================================================================

# System libraries
import functools
import pandas as pd
from collections import deque
from decimal import Decimal
import warnings

# GnuCash library
from gnucashxml import gnucashxml

# -------------------------------------------------------------------------------------------------
# Core Calculations
# -------------------------------------------------------------------------------------------------
def account_currency(account):
    # Determine account currency, handling potential nested commodities for mutual funds
    currency = account.commodity
    parent = account.parent
    while parent is not None and currency.space != "CURRENCY":
        currency = parent.commodity
        parent = parent.parent
    return currency

def account_position_at_dates(book, account, target_dates):
    """
    Calculate totals for multiple dates in one pass and return 
    all split records involved up to the latest date.
    """
    # Sort target dates to capture snapshots in order
    sorted_targets = sorted(list(set(target_dates)))
    max_date = sorted_targets[-1]
    
    totals_history = []
    target_idx = 0
    num_targets = len(sorted_targets)

    # Accumulators
    quantity = Decimal("0")
    value = Decimal("0") 
    cash_in = Decimal("0")
    cash_out = Decimal("0")
    income = Decimal("0")
    fees = Decimal("0")

    # splits_count tracks how many splits have been processed up to each target_date snapshot.
    # It is a running counter: when we capture the state for a target_date we record the
    # number of splits consumed so far, so no extra iteration is needed.
    splits_processed = 0
    splits_count_history = []  # parallel list to totals_history

    split_records = [] 
    txn_involved = set() 
    txn_type = {} 
    lots = deque() # FIFO tracking

    currency = account_currency(account).name

    # 1. Get and sort account-specific splits up to the max target_date
    sorted_splits = sorted(
        [s for s in account.splits if s.transaction.date.date() <= max_date],
        key=lambda s: (s.transaction.date, s.transaction.guid)
    )

    def calculate_totals_dict(current_date):
        
        """Helper to compute the totals dictionary at the current state."""
        if account.actype != "MUTUAL":
            return {
                "account_guid": account.guid,
                "account_name": account.name,
                "account_type": account.actype,
                "currency": currency,
                "date": current_date,
                "quantity": float(quantity),
                "current_price": 0.0,
                # For non-mutual accounts, we treat the "value" as the cost basis for simplicity, since we don't have a price per unit. 
                # Except for INCOME and EXPENSE accounts where "value" represents the total amount of transactions in local currency, not a cost basis.
                "cost_basis": float(value) if account.actype in ["INCOME", "EXPENSE"] else float(quantity),
                "market_value": float(quantity),
                "cash_in": 0.0, "cash_out": 0.0, "income": 0.0, "fees": 0.0,
                "realized_gain": 0.0, "unrealized_gain": 0.0, "total_gain": 0.0,
                "realized_return": 0.0, 
                "total_return": 0.0
            }
        
        # MUTUAL logic
        if quantity == 0:
            c_basis, c_price, m_value, u_gain = Decimal("0"), 0, 0, 0
            
        else:
            c_basis = sum(l['qty'] * l['price'] for l in lots)
            c_price = price_at_date(book, account, current_date)
            m_value = quantity * Decimal(str(c_price))
            u_gain = m_value - c_basis

        realized_gain = c_basis + cash_out - cash_in
        total_gain = realized_gain + u_gain
        realized_return = realized_gain + income
        total_return = total_gain + income

        return {
            "account_guid": account.guid,
            "account_name": account.name,
            "account_type": account.actype,
            "currency": currency,  
            "date": current_date,
            "quantity": float(quantity),
            "current_price": float(c_price),
            "cost_basis": float(c_basis),
            "market_value": float(m_value),
            "cash_in": float(cash_in),
            "cash_out": float(cash_out),
            "income": float(income),
            "fees": float(fees),
            "realized_gain": float(realized_gain),
            "unrealized_gain": float(u_gain),
            "total_gain": float(total_gain),
            "realized_return": float(realized_return),
            "total_return": float(total_return)
        }

    # 2. Iterate through splits
    for split in sorted_splits:
        split_date = split.transaction.date.date()

        # Capture state for dates that occur before the current split.
        # splits_processed hasn't been incremented yet, so its current value correctly
        # reflects the number of splits consumed up to (but not including) this one.
        while target_idx < num_targets and split_date > sorted_targets[target_idx]:
            totals_history.append(calculate_totals_dict(sorted_targets[target_idx]))
            splits_count_history.append(splits_processed)
            target_idx += 1

        quantity += split.quantity
        splits_processed += 1

        if account.actype != "MUTUAL":
            value += split.value
            split_records.append({
                "account_guid": account.guid,
                "account_name": account.name,
                "account_type": split.account.actype, 
                "transaction_guid": split.transaction.guid,
                "date": split_date, 
                "action": split.action,
                "quantity": float(split.quantity),
                "value": float(split.value),
                "txn_type": "non-mutual"
            })
        else:
            txn = split.transaction
            txn_guid = txn.guid
            
            if txn_guid not in txn_involved:
                txn_involved.add(txn_guid) 

                # Calculate transaction totals
                txn_total_quantity = sum(Decimal(s.quantity) for s in txn.splits if s.account == account)
                txn_total_value = sum(Decimal(s.value) for s in txn.splits if s.account == account)

                if txn_total_quantity > 0: txn_type[txn_guid] = "Buy"
                elif txn_total_quantity < 0: txn_type[txn_guid] = "Sell"
                elif txn_total_value == 0: txn_type[txn_guid] = "Dividend"
                elif txn_total_value > 0: txn_type[txn_guid] = "Capital Gain"
                else: txn_type[txn_guid] = "Capital Return"

                # Process all splits for the involved transaction (Logic from your Second Pass)
                for s_in_txn in txn.splits:
                    action_low = (s_in_txn.action or "").lower()
                    val_abs = abs(Decimal(s_in_txn.value))
                    acc_type = s_in_txn.account.actype

                    split_records.append({
                        "account_guid": account.guid,
                        "account_name": account.name,
                        "account_type": acc_type, 
                        "transaction_guid": txn_guid,
                        "date": txn.date.date(), 
                        "action": s_in_txn.action,
                        "quantity": float(s_in_txn.quantity),
                        "value": float(s_in_txn.value),
                        "txn_type": txn_type[txn_guid]
                    })

                    if not any(at in acc_type for at in ["MUTUAL", "INCOME", "EXPENSE"]):
                        continue

                    if "fee" in action_low:
                        if acc_type == "EXPENSE":
                            fees += val_abs
                            if txn_type[txn_guid] == "Buy": cash_in += val_abs
                            elif txn_type[txn_guid] in ["Sell", "Capital Gain"]: cash_out -= val_abs
                        elif acc_type == "MUTUAL":
                            income -= val_abs
                    elif acc_type == "INCOME":
                        if txn_type[txn_guid] == "Dividend": income += val_abs
                        else:
                            if s_in_txn.value < 0: cash_in -= val_abs
                            else: cash_out -= val_abs
                    elif acc_type == "MUTUAL": 
                        if s_in_txn.value > 0: cash_in += val_abs
                        else: cash_out += val_abs

            # FIFO Cost Basis Logic
            qty = split.quantity
            val = abs(split.value)
            if qty > 0:
                unit_cost = val / qty
                lots.append({'qty': qty, 'price': unit_cost})
            elif qty < 0:
                sell_qty_remaining = abs(qty)
                while sell_qty_remaining > 0 and lots:
                    oldest_lot = lots[0]
                    if oldest_lot['qty'] <= sell_qty_remaining:
                        sell_qty_remaining -= oldest_lot['qty']
                        lots.popleft()
                    else:
                        oldest_lot['qty'] -= sell_qty_remaining
                        sell_qty_remaining = 0
            elif qty == 0 and split.value < 0:
                current_total_basis = sum(l['qty'] * l['price'] for l in lots)
                if current_total_basis > 0:
                    reduction_factor = (current_total_basis - val) / current_total_basis
                    for lot in lots:
                        lot['price'] *= reduction_factor

    # 3. Fill remaining target dates after processing all splits.
    # splits_processed is now the total number of splits consumed, which is the
    # correct count for every remaining target_date (no new splits will appear).
    while target_idx < num_targets:
        totals_history.append(calculate_totals_dict(sorted_targets[target_idx]))
        splits_count_history.append(splits_processed)
        target_idx += 1

    # Embed splits_count into each totals snapshot so callers don't need to zip separately
    for snapshot, count in zip(totals_history, splits_count_history):
        snapshot["splits_count"] = count

    return totals_history, split_records

def price_at_date(book, account, target_date):
    """
    Retrieve the last known price for the commodity on or before target_date.
    """
    commodity_id = account.commodity.name
    price = book.get_price_at_date(commodity_id, target_date)
    if price is not None:
        return price.value
    else:
        warnings.warn(
            f"No price found for '{commodity_id}' on or before {target_date}. "
            f"Using 0 — unrealized_gain for this position will show as a full loss."
        )
        return Decimal("0")
    
def calculate_totals_multi_date(data_list):
    """
    Performs bottom-up aggregation and calculates all financial ratios 
    for all snapshots in data_list.
    Returns: (accounts_totals, currencies_totals)
    """
    accounts_totals = pd.DataFrame(data_list)
    # account_guid (not account_name) is the true unique key for an account: GnuCash allows
    # two different accounts to share the same display name in different branches of the tree,
    # which would otherwise silently merge unrelated accounts here.
    accounts_totals = accounts_totals.drop_duplicates(subset=['account_guid', 'date'])
    fields_to_sum = [
        "splits_count", "cost_basis", "market_value", "cash_in", 
        "cash_out", "income", "fees", "realized_gain", 
        "unrealized_gain", "total_gain", "realized_return", "total_return"
    ]

    # 1. Bottom-Up accumulation per date
    max_level = accounts_totals['level'].max()
    for current_lvl in range(max_level, 0, -1):
        level_totals = accounts_totals[accounts_totals['level'] == current_lvl].groupby(['account_parent_guid', 'date'])[fields_to_sum].sum().reset_index()
        
        accounts_totals.set_index(['account_guid', 'date'], inplace=True)
        level_totals.set_index(['account_parent_guid', 'date'], inplace=True)
        
        accounts_totals.update(level_totals)
        accounts_totals.reset_index(inplace=True)


    # 2. Derived fields with pd.NA
    accounts_totals['price'] = (accounts_totals['market_value'] / accounts_totals['quantity'].replace(0, pd.NA)).fillna(0.0).astype(float)
    accounts_totals['realized_return_percent'] = (accounts_totals['realized_return'] / accounts_totals['cash_in'].replace(0, pd.NA)).fillna(0.0).astype(float)
    accounts_totals['total_return_percent'] = (accounts_totals['total_return'] / accounts_totals['cash_in'].replace(0, pd.NA)).fillna(0.0).astype(float)
    
    # 3. Commodity Summary per date
    main_positions = accounts_totals[accounts_totals['level'] == 1].copy()
    currencies_totals = main_positions.groupby(['currency', 'date'])[fields_to_sum].sum().reset_index()

    currencies_totals['realized_return_percent'] = (
        currencies_totals['realized_return'] / currencies_totals['cash_in'].replace(0, pd.NA)
    ).fillna(0.0).astype(float)
    currencies_totals['total_return_percent'] = (
        currencies_totals['total_return'] / currencies_totals['cash_in'].replace(0, pd.NA)
    ).fillna(0.0).astype(float)  

    # 4. Ratios per date
    accounts_totals = accounts_totals.merge(
        accounts_totals[['account_guid', 'date', 'market_value']].rename(
            columns={'account_guid': 'account_parent_guid', 'market_value': 'parent_market_value'}
        ),
        on=['account_parent_guid', 'date'],
        how='left'
    )

    # Share of parent
    accounts_totals['share_of_parent_pct'] = (
        accounts_totals['market_value'] / 
        accounts_totals['parent_market_value'].replace(0, pd.NA)
    ).fillna(0.0).astype(float)

    # Share of commodity for level 1 accounts (main positions), 0 for others
    accounts_totals = accounts_totals.merge(
    currencies_totals[['currency', 'date', 'market_value']].rename(
        columns={'market_value': 'commodity_total_value'}
    ),
    on=['currency', 'date'],
    how='left'
    )
    accounts_totals['share_of_commodity_pct'] = 0.0
    mask_lvl_1 = accounts_totals['level'] == 1
    accounts_totals.loc[mask_lvl_1, 'share_of_commodity_pct'] = (
        accounts_totals.loc[mask_lvl_1, 'market_value'] / 
        accounts_totals.loc[mask_lvl_1, 'commodity_total_value'].replace(0, pd.NA)
    ).fillna(0.0).astype(float)

    accounts_totals.drop(columns=['parent_market_value', 'commodity_total_value'], inplace=True)

    return accounts_totals, currencies_totals

def add_profit_percent_metrics(df_pivot, dates):
    """
    Add realized_profit_percent and total_profit_percent columns for every historical
    date in the pivoted (flattened) data frame.

    Given the latest date (max of "dates"):
        realized_profit_percent_<date> = (total_gain_<latest> - total_gain_<date>) / cash_in_<latest>
        total_profit_percent_<date>    = (total_return_<latest> - total_return_<date>) / cash_in_<latest>

    Requires df_pivot to already contain the flattened "cash_in_<date>", "total_gain_<date>"
    and "total_return_<date>" columns produced by the pivot step. The latest-date columns
    (cash_in, total_gain, total_return) are looked up once and reused for every date, so the
    cost stays O(num_dates) regardless of row count (fully vectorized per date, no per-row loop).
    """
    latest_suffix = max(dates).strftime('%Y_%m_%d')
    cash_in_latest = df_pivot[f'cash_in_{latest_suffix}'].replace(0, pd.NA)
    realized_return_latest = df_pivot[f'realized_return_{latest_suffix}']
    total_return_latest = df_pivot[f'total_return_{latest_suffix}']

    for dt in dates:
        suffix = dt.strftime('%Y_%m_%d')
        df_pivot[f'realized_profit_percent_{suffix}'] = (
            (realized_return_latest - df_pivot[f'realized_return_{suffix}']) / cash_in_latest
        ).fillna(0.0).astype(float)
        df_pivot[f'total_profit_percent_{suffix}'] = (
            (total_return_latest - df_pivot[f'total_return_{suffix}']) / cash_in_latest
        ).fillna(0.0).astype(float)

    return df_pivot

def get_historical_metrics_by_account(df):
    """
    Pivots ALL financial metrics into columns grouped by date.
    Structure: account_name, market_value (date1), cost_basis (date1), ..., market_value (date2), etc.
    """
    # Define metrics we want to see historically
    metrics = [
        "quantity", "price", "market_value", "cost_basis", "cash_in", "cash_out", 
        "income", "fees", "realized_gain", "unrealized_gain", "total_gain", 
        "realized_return", "realized_return_percent", 
        "total_return", "total_return_percent",
        "splits_count",
        'share_of_parent_pct', 'share_of_commodity_pct'
    ]

    # 1. Pivot with multiple values.
    # account_guid (not account_name) is used as the pivot index: two different accounts can
    # share the same display name in different branches of the GnuCash tree, and pivoting on
    # the name would silently collapse them into a single row.
    df_pivot = df.pivot_table(
        index=['account_guid'],
        columns='date',
        values=metrics,
        aggfunc='first'
    )
    
    # 2. Flatten MultiIndex columns and format names: "metric (YYYY-MM-DD)"
    # df_pivot.columns is a MultiIndex: (metric, date)
    df_pivot.columns = [f"{metric}_{dt.strftime('%Y_%m_%d')}" for metric, dt in df_pivot.columns]
    df_pivot.reset_index(inplace=True)
    df_pivot = df_pivot.fillna(0.0)

    # 2.b. Add realized_profit_percent and total_profit_percent for every date, benchmarked
    # against the latest date's total_gain / total_return / cash_in.
    dates = sorted(df['date'].unique())
    df_pivot = add_profit_percent_metrics(df_pivot, dates)

    # 3. Merge with latest static info (level, commodity, etc.). account_name is kept here only
    # as a display attribute — account_guid remains the join key.
    latest_date = df['date'].max()
    static_cols = ['level', 'account_parent_name', 'account_guid', 'account_name', 'currency', 'account_type']
    df_latest_static = df[df['date'] == latest_date][static_cols].copy()
    df_historical_metrics_by_account = df_latest_static.merge(df_pivot, on='account_guid', how='left')

    return df_historical_metrics_by_account

def get_historical_metrics_by_currency(df):
    """
    Pivots ALL financial metrics into columns grouped by date.
    Structure: account_name, market_value (date1), cost_basis (date1), ..., market_value (date2), etc.
    """
    # Define metrics we want to see historically
    # metrics = ["market_value"]
    metrics = [
        "cost_basis", "market_value", "cash_in", 
        "cash_out", "income", "fees", "realized_gain", 
        "unrealized_gain", "total_gain", 
        "realized_return", "realized_return_percent",
        "total_return", "total_return_percent"
    ]

    # 1. Pivot with multiple values
    df_pivot = df.pivot_table(
        index=['currency'],
        columns='date',
        values=metrics,
        aggfunc='first'
    )
    
    # 2. Flatten MultiIndex columns and format names: "metric (YYYY-MM-DD)"
    # df_pivot.columns is a MultiIndex: (metric, date)
    df_pivot.columns = [f"{metric}_{dt.strftime('%Y_%m_%d')}" for metric, dt in df_pivot.columns]
    df_pivot.reset_index(inplace=True)
    df_pivot = df_pivot.fillna(0.0)

    # 2.b. Add realized_profit_percent and total_profit_percent for every date, benchmarked
    # against the latest date's total_gain / total_return / cash_in.
    dates = sorted(df['date'].unique())
    df_pivot = add_profit_percent_metrics(df_pivot, dates)

    # 3. Merge with latest static info (level, commodity, etc.)
    latest_date = df['date'].max()
    static_cols = ['currency']
    df_latest_static = df[df['date'] == latest_date][static_cols].copy()
    df_historical_metrics_by_currency = df_latest_static.merge(df_pivot, on='currency', how='left')

    
    return df_historical_metrics_by_currency

def filter_accounts(book, actypes_to_include, min_date, max_date, all_branch_level1=False):
    """
    Filter accounts based on their type and the presence of relevant history.
    An account is relevant if it has splits before the latest target date or if any of its descendants is relevant.

    Parameter: all_branch_level1 (bool)
    -----------------------------------------------------------------------
    Controls whether the level-1 branch inclusion rule is applied.

    Example account tree (actypes_to_include = ["MUTUAL", "BANK"]):
        Investments  (ASSET)         <- level 1
            ├── FundA    (MUTUAL)    <- has splits  -> always relevant
            └── CashHold (ASSET)    <- no splits   -> actype NOT in actypes_to_include

    all_branch_level1 = False (default):
        Only accounts whose actype is in actypes_to_include AND that are
        individually relevant are included.
        Result: [Investments, FundA]   (CashHold excluded — wrong actype)

    all_branch_level1 = True:
        If at least one descendant of a level-1 account qualifies (actype in
        actypes_to_include AND has relevant history), then ALL descendants of
        that level-1 account are included regardless of their own actype.
        Result: [Investments, FundA, CashHold]  (CashHold included even though
                its actype is ASSET, not in actypes_to_include)
    -----------------------------------------------------------------------
    """
    # Candidate pool: all accounts regardless of actype (needed for all_branch_level1 mode)
    all_accounts_unfiltered = [acc for acc, _, _ in book.walk()]

    # Strict candidate pool: only accounts whose type is in actypes_to_include
    all_accounts = [acc for acc in all_accounts_unfiltered if acc.actype in actypes_to_include]

    # Map which strictly-typed accounts have relevant history (splits up to max_date)
    active_accounts = {
        acc.guid for acc in all_accounts
        if any(s.transaction.date.date() <= max_date for s in acc.splits)
    }

    _relevance_cache = {}
    def is_relevant(account):
        # An account is relevant if it has history
        # OR if any of its descendants is relevant.
        if account.guid in _relevance_cache:
            return _relevance_cache[account.guid]
        result = account.guid in active_accounts or any(
            is_relevant(child) for child in account.children
        )
        _relevance_cache[account.guid] = result
        return result

    # Base relevant set: accounts with correct actype that are individually relevant
    relevant_accounts = [acc for acc in all_accounts if is_relevant(acc)]

    if all_branch_level1:
        # Identify the level-1 ancestor (guid) of an account by walking up the parent chain,
        # instead of parsing account.fullname().split(':'). This avoids ambiguity in the rare
        # case an account name itself contains a ':' character, and is not the recursion used
        # by is_relevant() (that one climbs the other way, from an account to its descendants).
        _level1_guid_cache = {}
        def level1_ancestor_guid(account):
            if account.guid in _level1_guid_cache:
                return _level1_guid_cache[account.guid]
            node = account
            while node.parent is not None and node.parent.parent is not None:
                node = node.parent
            _level1_guid_cache[account.guid] = node.guid
            return node.guid

        # Identify the level-1 accounts that have at least one relevant descendant
        # (i.e. their branch qualifies under the strict actype rule).
        qualifying_level1_guids = {
            level1_ancestor_guid(acc) for acc in relevant_accounts
        }

        # Collect all accounts (any actype) whose level-1 ancestor is in the qualifying set
        branch_accounts = [
            acc for acc in all_accounts_unfiltered
            if level1_ancestor_guid(acc) in qualifying_level1_guids
        ]

        relevant_accounts = branch_accounts

    # Set of account guids that have at least 1 split in [min_date, max_date]
    accounts_with_splits_in_range = {
        acc.guid for acc in relevant_accounts
        if any(min_date <= s.transaction.date.date() <= max_date for s in acc.splits)
    }

    print("Processing {} relevant accounts of {} filtered of {} total accounts...".format(
        len(relevant_accounts), len(all_accounts), len(all_accounts_unfiltered) 
    ))

    return relevant_accounts, accounts_with_splits_in_range

def generate_accounts_position(gnucash_book, target_dates, actypes_to_include, all_branch_level1=False):
    # ---------------------------------------------------------------------------------------------------------------------------------------
    # Generate 4 Data Frames with data from GnuCash accounts structure,
    # for accounts with type in actypes_to_include":
    #       1. df_1: Totals for all accounts per date.
    #       2. df_2: Currency totals per date.
    #       3. df_3: Historical metrics pivoted by account.
    #       4. df_4: Historical metrics pivoted by currency.
    # The process is done in 2 steps:
    # ---------------------------------------------------------------------------------------------------------------------------------------
    # 0. Initialize accumulators to store results and control duplicates
    data_list = []
    min_date = min(target_dates)
    max_date = max(target_dates)

    with gnucashxml.from_filename(gnucash_book) as book:
        # Flatten the account tree using the existing walk() method.
        # Pass all_branch_level1 to optionally include entire level-1 branches
        # even when some sibling accounts have actypes not in actypes_to_include.
        relevant_accounts, accounts_with_splits_in_range = filter_accounts(
            book, actypes_to_include, min_date, max_date, all_branch_level1=all_branch_level1
        )

        for account in relevant_accounts:
            
            # Determine hierarchy level based on the full name string (e.g., "Assets:Bank:Savings")
            full_path = account.fullname()
            level = len(full_path.split(':')) if full_path else 0
            
            # Calculate position metrics for the specific account across all target dates
            pos_totals, _ = account_position_at_dates(book, account, target_dates)

            # -----------------------------------------------------------------------
            # Apply inclusion filter (criteria evaluated per account):
            #   A. market_value != 0 in at least one target_date snapshot.
            #   B. at least 1 split in [min_date, max_date].
            # -----------------------------------------------------------------------
            satisfies_A = any(pos["market_value"] != 0 for pos in pos_totals)
            satisfies_B = account.guid in accounts_with_splits_in_range

            if not account.children and not satisfies_A and not satisfies_B:
                continue
            
            for pos in pos_totals:
                data_list.append({
                    "level": level,
                    "children_count": len(account.children),
                    "account_parent_guid": account.parent.guid if account.parent else None,
                    "account_parent_name": account.parent.name if account.parent else None,
                    "account_guid": pos["account_guid"],
                    "account_name": pos["account_name"],
                    "account_type": pos["account_type"],
                    "currency": pos["currency"],
                    "date": pos["date"],
                    "splits_count": pos["splits_count"],
                    "quantity": pos["quantity"],
                    "price": pos["current_price"],
                    "cost_basis": pos["cost_basis"],
                    "market_value": pos["market_value"],
                    "cash_in": pos["cash_in"],
                    "cash_out": pos["cash_out"],
                    "income": pos["income"],
                    "fees": pos["fees"],
                    "realized_gain": pos["realized_gain"],
                    "unrealized_gain": pos["unrealized_gain"],
                    "total_gain": pos["total_gain"],
                    "realized_return": pos["realized_return"],
                    "total_return": pos["total_return"],
                })

    # 1.b. Create the data frames with totals for parents accounts
    df_1, df_2 = calculate_totals_multi_date(data_list)

    # 1.c. Create the data frame with historical metrics for all accounts and all target_dates (pivoted with metrics as columns and date as suffix)
    df_3 = get_historical_metrics_by_account(df_1)
    df_4 = get_historical_metrics_by_currency(df_2)

    return df_1, df_2, df_3, df_4  # accounts_totals, currencies_totals, historical_metrics_by_account, historical_metrics_by_currency