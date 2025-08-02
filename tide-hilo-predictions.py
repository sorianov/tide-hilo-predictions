import argparse
from datetime import datetime

import requests
from docx import Document
from docx.shared import RGBColor

BASE_URL = 'https://api.tidesandcurrents.noaa.gov/api/prod/datagetter'
SUN_API = 'https://api.sunrise-sunset.org/json'


def valid_date(datestr):
    try:
        return datetime.strptime(datestr, '%Y-%m-%d')
    except ValueError:
        print("Not a valid date. Please enter a date in the format YYYY-MM-DD")
        exit(1)


def get_tide_predictions(start_date, end_date, station):
    payload = {
        "station": station,
        "product": "predictions",
        "datum": "MLLW",
        "time_zone": "lst_ldt",
        "interval": "hilo",
        "units": "english",
        "format": "json"
    }

    if start_date and end_date:
        payload["begin_date"] = start_date.strftime('%Y%m%d')
        payload["end_date"] = end_date.strftime('%Y%m%d')
    else:
        payload["begin_date"] = datetime.today().strftime('%Y%m%d')
        payload["range"] = 30
    res = requests.get(BASE_URL, params=payload)

    if res.ok:
        res_json = res.json()
        if res_json.get("predictions"):
            return res_json["predictions"]
        else:
            print(f"No predictions returned: {res_json}")
            exit(2)

    print(f"Request failed: {res}")
    return None


def create_time_objects(predictions):
    _ = []
    for prediction in predictions:
        dt = datetime.strptime(prediction["t"], "%Y-%m-%d %H:%M")
        prediction["t"] = dt
        prediction["date"] = dt.date()
        prediction["time"] = f"{dt.strftime('%I:%M')}{dt.strftime('%p').lower()}"
        _.append(prediction)

    return _


def sort_predictions(predictions, sort_key="t"):
    predictions.sort(key=lambda x: x[sort_key])

    return predictions


def group_predictions(predictions, group_key="date"):
    group = {}
    for prediction in predictions:
        gkey = prediction[group_key]
        prediction_group = group.get(gkey, [])
        prediction_group.append(prediction)
        group[gkey] = prediction_group

    return group


def expand_tide_values(predictions):
    _ = []
    for prediction in predictions:
        prediction["type"] = "high tide" if prediction["type"] == "H" else "low tide"
        _.append(prediction)

    return _


def add_sun_hours(grouped_predictions, latitude, longitude):
    _ = {}
    for day, predictions in grouped_predictions.items():
        payload = {
            "lat": latitude,
            "lng": longitude,
            "date": day,
            "tzid": "America/Los_Angeles"
        }
        res = requests.get(SUN_API, params=payload)
        if res.ok:
            res_json = res.json()
            if not res_json.get("status") == "OK":
                print(f"Sun hours request failed: {res_json}")
                exit(4)
            sunrise = res_json.get("results").get("sunrise")
            sunrise = datetime.strptime(sunrise, "%I:%M:%S %p")
            sunrise = f"{sunrise.strftime('%I:%M')}{sunrise.strftime('%p').lower()}"

            sunset = res_json.get("results").get("sunset")
            sunset = datetime.strptime(sunset, "%I:%M:%S %p")
            sunset = f"{sunset.strftime('%I:%M')}{sunset.strftime('%p').lower()}"

            _[day] = {
                "sun_hours": f"{sunrise}-{sunset}",
                "predictions": predictions
            }

        else:
            print(f"Sun hours request failed: {res}")
            exit(5)

    return _


def mold_predictions(data, latitude, longitude):
    _ = create_time_objects(data)
    _ = sort_predictions(_)
    _ = expand_tide_values(_)
    _ = group_predictions(_)
    _ = add_sun_hours(_, latitude, longitude)

    return _


def export_document(data, filename):
    document = Document()
    for day, data in data.items():
        sun_hours = data.get("sun_hours")
        predictions = data.get("predictions")

        p = document.add_paragraph()
        _ = p.add_run(f"{day.strftime('%A, %B')} {day.strftime('%d').replace('0', '')}, {day.strftime('%Y')}. ")
        _.bold = True
        _.font.color.rgb = RGBColor(109, 158, 235)

        p.add_run("Sun ").bold = True
        p.add_run(f"{sun_hours}. ")
        for i, prediction in enumerate(predictions):
            if i:
                p.add_run(', ')

            p.add_run(f"{prediction["type"]} ").bold = True
            p.add_run(f"{prediction['time'].lower()} ({prediction['v']}ft)")

    document.save(filename)


def main(args):
    data = get_tide_predictions(args.start_date, args.end_date, args.station)
    if not data:
        print(f"No data found: {data}")
        exit(3)

    data = mold_predictions(data, args.latitude, args.longitude)
    export_document(data, args.output_file)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("-s", "--start-date", type=valid_date, help="Start date of prediction range in YYYY-MM-DD")
    parser.add_argument("-e", "--end-date", type=valid_date, help="End date of prediction range in YYYY-MM-DD")
    parser.add_argument("-t", "--station", type=str, default="9440422", help="Station id")
    parser.add_argument("--latitude", type=str, default="46.1066666667", help="Station latitude")
    parser.add_argument("--longitude", type=str, default="-122.955", help="Station longitude")
    parser.add_argument("--output-file", type=str, default="predictions.docx", help="Filename of exported document")

    main(parser.parse_args())
