# ===============================================================================================
# days_functions.py 
# -----------------------------------------------------------------------------------------------       
# Functions for business day and others
# ===============================================================================================
 
import argparse
from datetime import date, datetime, timedelta

def is_business_day(dt, holidays):
    # Verify if a date is a business day (not weekend and not holiday)
    return dt.weekday() < 5 and dt.date() not in holidays

def business_day_before(date_ref, holidays):
    # Find the previous business day before the reference date.
    dt = date_ref - timedelta(days=1)
    while not is_business_day(dt, holidays):
        dt -= timedelta(days=1)
    return dt.date()

def business_day_next(date_ref, holidays):
    # Find the next business day after the reference date.
    dt = date_ref + timedelta(days=1)
    while not is_business_day(dt, holidays):
        dt += timedelta(days=1)
    return dt.date()

def quote_date(date_time_ref, holidays, cut_off_time):
    """
    Parameters:
      date_time_ref: datetime reference
      holidays: holidays dates list (datetime.date) 
    """
    cut_off_time = datetime.strptime(cut_off_time, "%H:%M").time() # start time of the first quote in a business day
    
    # If the time is before cut_off_time -> return the previous business day
    if date_time_ref.time() < cut_off_time:
        return business_day_before(date_time_ref, holidays)
    
    # If the reference date is a business day and the time >= cut_off_time -> return the same date
    if is_business_day(date_time_ref, holidays):
        return date_time_ref.date()
    
    # If the reference date is not a business day -> return the previous business day
    return business_day_before(date_time_ref, holidays)

def parse_date(date_str):
    """Parser date in different formats"""
    formats = ["%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%Y/%m/%d", "%d.%m.%Y"]
    
    for format in formats:
        try:
            dt = datetime.strptime(date_str, format)
            return date(dt.year, dt.month, dt.day)
        
        except ValueError:
            continue

    # If no format works, raise an error
    raise argparse.ArgumentTypeError(
        f"Invalid date: {date_str}. Use: dd/mm/yyyy, dd-mm-yyyy, yyyy-mm-dd, yyyy/mm/dd or dd.mm.yyyy"
    )


