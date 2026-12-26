#!/bin/bash
#
# Smoke test for docx2pages
# Builds release and runs conversion for all fixtures.
# Returns non-zero on any failure.
#
# Options:
#   --quick    Skip large fixtures (large.docx) for faster testing
#   --no-build Skip the build step (use existing binary)
#
set -eo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_DIR="$(dirname "$SCRIPT_DIR")"
python="${PYTHON3:-python3}"

# Parse arguments
QUICK_MODE=false
SKIP_BUILD=false
for arg in "$@"; do
    case $arg in
        --quick)
            QUICK_MODE=true
            shift
            ;;
        --no-build)
            SKIP_BUILD=true
            shift
            ;;
    esac
done

# Colors for output
RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
CYAN='\033[0;36m'
NC='\033[0m' # No Color

echo "=========================================="
echo "docx2pages Smoke Test"
echo "=========================================="
if [[ "$QUICK_MODE" == "true" ]]; then
    echo -e "${YELLOW}Quick mode: skipping large fixtures${NC}"
fi
echo ""

# Check for template file
TEMPLATE="${TEMPLATE:-$HOME/Documents/PagesDefaultStyles.pages}"
if [[ ! -e "$TEMPLATE" ]]; then
    # Try common locations
    for t in \
        "$HOME/Documents/PagesDefaultStyles.pages" \
        "$HOME/Templates/PagesDefaultStyles.pages" \
        "$PROJECT_DIR/templates/PagesDefaultStyles.pages" \
        "/tmp/PagesDefaultStyles.pages"
    do
        if [[ -e "$t" ]]; then
            TEMPLATE="$t"
            break
        fi
    done
fi

if [[ ! -e "$TEMPLATE" ]]; then
    echo -e "${YELLOW}Warning: No template found.${NC}"
    echo "Please set TEMPLATE environment variable or place a .pages template at:"
    echo "  $HOME/Documents/PagesDefaultStyles.pages"
    echo ""
    echo "To create a minimal template:"
    echo "  1. Open Pages and create a new blank document"
    echo "  2. Save it as PagesDefaultStyles.pages"
    echo ""
    echo "Skipping smoke test (template required)."
    exit 0
fi

echo "Template: $TEMPLATE"
echo ""

# Check for required Python dependencies
echo "Checking Python dependencies..."
if ! "$python" -c "import defusedxml" 2>/dev/null; then
    echo -e "${RED}✗ defusedxml not installed${NC}"
    echo "Install with: pip3 install defusedxml"
    exit 1
fi
echo -e "${GREEN}✓ defusedxml installed${NC}"
echo ""

# Step 1: Build release
if [[ "$SKIP_BUILD" == "true" ]]; then
    echo "Step 1: Skipping build (--no-build)"
else
    echo "Step 1: Building release..."
    cd "$PROJECT_DIR"
    if swift build -c release 2>&1; then
        echo -e "${GREEN}✓ Build succeeded${NC}"
    else
        echo -e "${RED}✗ Build failed${NC}"
        exit 1
    fi
fi

BINARY="$PROJECT_DIR/.build/release/docx2pages"
if [[ ! -x "$BINARY" ]]; then
    echo -e "${RED}✗ Binary not found: $BINARY${NC}"
    exit 1
fi

echo ""

# Step 2: Regenerate fixtures
echo "Step 2: Regenerating fixtures..."
OUTPUT_DIR="$(mktemp -d "${TMPDIR:-/tmp}/docx2pages-smoke.XXXXXXXX")"
FIXTURES_DIR="$OUTPUT_DIR/fixtures"
"$python" "$SCRIPT_DIR/create_fixtures.py" --output-dir "$FIXTURES_DIR"
echo ""

# Step 3: Report the private output location
echo "Step 3: Output location"
echo "Output: $OUTPUT_DIR"
echo ""

# Step 4: Run conversions
echo "Step 4: Running conversions..."
echo ""

PASSED=0
REJECTED=0
FAILED=0
SKIPPED=0
FIXTURES=()
TIMINGS=()
TOTAL_TIME=0

# Fixtures to skip in quick mode
LARGE_FIXTURES=("large")

for docx in "$FIXTURES_DIR"/*.docx; do
    if [[ ! -f "$docx" ]]; then
        continue
    fi

    name=$(basename "$docx" .docx)
    output="$OUTPUT_DIR/${name}.pages"
    FIXTURES+=("$name")

    # Skip large fixtures in quick mode
    if [[ "$QUICK_MODE" == "true" ]]; then
        skip=false
        for large in "${LARGE_FIXTURES[@]}"; do
            if [[ "$name" == "$large" ]]; then
                skip=true
                break
            fi
        done
        if [[ "$skip" == "true" ]]; then
            echo -e "  Skipping $name.docx... ${YELLOW}SKIP${NC} (quick mode)"
            ((++SKIPPED))
            TIMINGS+=("0.00")
            continue
        fi
    fi

    echo -n "  Converting $name.docx... "

    # Capture start time
    start_time=$("$python" -c 'import time; print(time.time())')

    # Keep the real exit code and error for every fixture.
    log="$OUTPUT_DIR/$name.log"
    status=0
    "$BINARY" -i "$docx" -o "$output" -t "$TEMPLATE" --strict --overwrite \
        >"$log" 2>&1 || status=$?

    end_time=$("$python" -c 'import time; print(time.time())')
    elapsed=$("$python" -c "print(f'{$end_time - $start_time:.2f}')")
    TIMINGS+=("$elapsed")
    TOTAL_TIME=$("$python" -c "print(f'{$TOTAL_TIME + $end_time - $start_time:.2f}')")

    if [[ "$name" == empty ]]; then
        # This deliberately empty DOCX has a full ZIP container. Strict mode
        # must refuse it before Pages opens and leave no output behind.
        if [[ $status -eq 1 && ! -e "$output" ]] &&
            grep -Eq '^Error: Strict mode: Parser returned zero blocks from a non-trivial file \([0-9]+ bytes\)$' "$log"; then
            echo -e "${GREEN}✓ Strict rejection verified${NC}"
            ((++REJECTED))
            continue
        fi
    elif [[ $status -eq 0 && -s "$output" ]]; then
        echo -e "${GREEN}✓ PASS${NC} ${CYAN}(${elapsed}s)${NC}"
        ((++PASSED))
        continue
    fi
    echo -e "${RED}✗ FAIL (exit $status)${NC} ${CYAN}(${elapsed}s)${NC}"
    tail -12 "$log"
    ((++FAILED))
done

echo ""
echo "=========================================="
echo "Results"
echo "=========================================="
echo ""
if [[ ${#FIXTURES[@]} -ne 11 ]]; then
    echo "Expected all 11 DOCX fixtures" >&2
    exit 1
fi
echo "Total fixtures: ${#FIXTURES[@]}"
echo "Strict rejections verified: $REJECTED"
echo -e "Passed:  ${GREEN}$PASSED${NC}"
echo -e "Failed:  ${RED}$FAILED${NC}"
if [[ $SKIPPED -gt 0 ]]; then
    echo -e "Skipped: ${YELLOW}$SKIPPED${NC}"
fi
echo ""
echo -e "Total time: ${CYAN}${TOTAL_TIME}s${NC}"
echo ""

# Print timing summary for non-zero times
echo "Timing breakdown:"
for i in "${!FIXTURES[@]}"; do
    if [[ "${TIMINGS[$i]}" != "0.00" ]]; then
        printf "  %-20s %ss\n" "${FIXTURES[$i]}" "${TIMINGS[$i]}"
    fi
done
echo ""

if [[ $FAILED -gt 0 ]]; then
    echo -e "${RED}✗ SMOKE TEST FAILED${NC}"
    exit 1
else
    echo -e "${GREEN}✓ SMOKE TEST PASSED${NC}"
    echo ""
    echo "Output files in: $OUTPUT_DIR"
    exit 0
fi
