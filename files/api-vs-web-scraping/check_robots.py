"""Before scraping: what does the site's robots.txt say about our page? (It is a request, not a contract:
read the site's terms too.)"""
from urllib.robotparser import RobotFileParser

from polite import ECB, FEED_URL, HEADERS, PAGE_URL, fetch, save

resp, _ = fetch(ECB + "/robots.txt")
save("ecb_robots.txt", resp.text)
rules = RobotFileParser()
rules.parse(resp.text.splitlines())
agent = HEADERS["User-Agent"]
print("GET " + ECB + "/robots.txt")
print("  HTTP " + str(resp.status_code) + " · " + str(len(resp.text.splitlines())) + " lines")
print("  Rates page allowed for us: " + ("yes" if rules.can_fetch(agent, PAGE_URL) else "NO"))
print("  XML file allowed for us:   " + ("yes" if rules.can_fetch(agent, FEED_URL) else "NO"))
delay = rules.crawl_delay(agent)
print("  Crawl-delay asked: " + (str(delay) + " s" if delay else "none"))
