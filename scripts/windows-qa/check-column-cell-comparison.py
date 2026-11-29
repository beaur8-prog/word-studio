"""Compare transient baseline and candidate reports without publishing document content."""

import json
import os
from pathlib import Path
import sys


def stages(log, marker):
    records = [json.loads(line.split(marker + " ", 1)[1])
               for line in log.splitlines() if line.startswith(marker + " ")]
    assert sorted(item["generation"] for item in records) == [0, 1, 2], "Incomplete stage coverage"
    return sorted(records, key=lambda item: item["generation"])


def errors(stage):
    result = {}
    for cell in stage["compared"]:
        assert len(cell["stored"]) == len(cell["paragraphs"]), "Paragraph identity changed"
        for index, (expected, actual) in enumerate(zip(cell["stored"], cell["paragraphs"])):
            assert isinstance(expected, int) and expected > 0
            result[cell["row"], cell["col"], index] = abs(actual["lines"] - expected)
    assert result
    return result


def main(mode):
    folder = Path(os.environ["RUNNER_TEMP"])
    before, after = [(folder / f"layout-{version}.log").read_text(encoding="utf-8-sig")
                     for version in ("baseline", "current")]
    if mode in ("container-stable", "container-gain"):
        gained = False
        for a, b in zip(stages(before, "WINDOWS_CONTAINER_FLOW"), stages(after, "WINDOWS_CONTAINER_FLOW")):
            prior, current = [{c["index"]:c for c in report["measured"]} for report in (a, b)]
            assert prior.keys() == current.keys() and prior, "Missing native table identity"
            assert a["sourcePages"] == b["sourcePages"] and abs(b["pages"]-b["sourcePages"]) <= abs(a["pages"]-a["sourcePages"])
            assert set(a["correct"]) <= set(b["correct"]), "A previously correct paragraph left its original page"
            for index, cell in current.items():
                old = prior[index]
                assert not old["pageMatch"] or cell["pageMatch"], "Lost a source table page"
                assert cell["error"] <= old["error"] + .15, "Increased physical cell height error"
                gained |= cell["error"] + 1 < old["error"]
        if mode == "container-gain":
            assert gained, "No additional reduction of container height on this platform"
        return
    if mode == "exact":
        marker = "WINDOWS_DISPOSABLE_WIDTH_TRIAL"
        for prior, current in zip(stages(before, marker), stages(after, marker)):
            assert prior["compared"] == current["compared"] > 0
            old, new = set(prior["exact"]), set(current["exact"])
            assert old <= new, "A previously exact paragraph lost an observed line end"
            assert (new - old) & set(current["appliedExact"]), "No additional exact paragraph at the stored character width"
        return
    if mode == "stable":
        for change in stages(after, "WINDOWS_PAIRED_CELL_CHANGES"):
            assert not any(change["lostByRow"].values()), "A previously correct cell moved off its source pages"
        for base, candidate in zip(stages(before, "WINDOWS_MERGE_BOUNDARY"),
                                   stages(after, "WINDOWS_MERGE_BOUNDARY")):
            assert base["referencePages"] == candidate["referencePages"]
            pages = candidate["referencePages"]
            assert abs(candidate["pages"] - pages) <= abs(base["pages"] - pages), "Total page error increased"
            assert candidate["samePage"] >= base["samePage"], "Fewer unambiguous cells on their source page"
    for base, candidate in zip(stages(before, "WINDOWS_OVERSIZE_ROW_PARAGRAPHS"),
                               stages(after, "WINDOWS_OVERSIZE_ROW_PARAGRAPHS")):
        prior, current = errors(base), errors(candidate)
        assert prior.keys() == current.keys(), "The comparison lost a paragraph"
        if mode == "stable":
            assert all(current[k] <= prior[k] for k in prior), "A paragraph moved farther from its source line count"
        elif mode == "improvement":
            assert sum(current.values()) < sum(prior.values()), "No measured reduction in surplus lines"
        else:
            raise ValueError("Unknown comparison")


if __name__ == "__main__":
    main(sys.argv[1])
