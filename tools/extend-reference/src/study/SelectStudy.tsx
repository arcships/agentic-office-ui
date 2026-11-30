/*
 * Select study surface (issue #265).
 *
 * One state per page load: `select-study.html?state=open&theme=light`.
 * The renderer is the full upstream Select (Base UI root, trigger, popup,
 * scroll arrows, item indicator), not the closed-trigger vendor copy.
 */
import * as React from "react";

import fixtureSource from "../../../select-study/fixtures.json";
import {
  Select,
  SelectButton,
  SelectGroup,
  SelectGroupLabel,
  SelectItem,
  SelectPopup,
  SelectSeparator,
  SelectTrigger,
  SelectValue,
} from "../upstream/components/ui/select";

interface Option {
  value: string;
  label: string;
  disabled?: boolean;
}

interface Group {
  label: string;
  options: Option[];
}

interface FormatFixtures {
  label: string;
  value: string;
  placeholder: string;
  groups: Group[];
}

interface FontFixtures {
  label: string;
  value: string;
  placeholder: string;
  options: string[];
}

const fixtures = fixtureSource as { formats: FormatFixtures; fonts: FontFixtures };

const STATE_IDS = [
  "trigger-default",
  "trigger-hover",
  "trigger-pressed",
  "trigger-focus",
  "trigger-disabled",
  "trigger-invalid",
  "trigger-placeholder",
  "trigger-sm",
  "trigger-lg",
  "open",
  "highlighted",
  "checked",
  "disabled-item",
  "scroll",
  "scroll-bottom",
  "keyboard",
  "typeahead",
  "grouped",
  "item-aligned",
  "popper",
  "placeholder-open",
  "select-button",
] as const;

type StateId = (typeof STATE_IDS)[number];

const formatGroups = fixtures.formats.groups;
const flatFormats = formatGroups.flatMap((group) => group.options);

function FormatSelect({
  defaultValue = "word",
  open = false,
  alignItemWithTrigger = false,
  size,
}: {
  defaultValue?: string | null;
  open?: boolean;
  alignItemWithTrigger?: boolean;
  size?: "sm" | "lg";
}) {
  const [value, setValue] = React.useState<string | null>(defaultValue);
  return (
    <Select
      value={value}
      onValueChange={(next) => setValue(next as string | null)}
      defaultOpen={open}
      items={flatFormats.map(({ value: itemValue, label }) => ({ value: itemValue, label }))}
    >
      <SelectTrigger
        aria-label={fixtures.formats.label}
        className="w-[320px]"
        size={size}
      >
        <SelectValue placeholder={fixtures.formats.placeholder} />
      </SelectTrigger>
      <SelectPopup alignItemWithTrigger={alignItemWithTrigger}>
        {formatGroups.map((group, index) => (
          <React.Fragment key={group.label}>
            {index > 0 ? <SelectSeparator /> : null}
            <SelectGroup>
              <SelectGroupLabel>{group.label}</SelectGroupLabel>
              {group.options.map((option) => (
                <SelectItem
                  key={option.value}
                  value={option.value}
                  disabled={option.disabled}
                >
                  {option.label}
                </SelectItem>
              ))}
            </SelectGroup>
          </React.Fragment>
        ))}
      </SelectPopup>
    </Select>
  );
}

function FontSelect({ open = false }: { open?: boolean }) {
  const [value, setValue] = React.useState<string | null>(fixtures.fonts.value);
  return (
    <Select
      value={value}
      onValueChange={(next) => setValue(next as string | null)}
      defaultOpen={open}
      items={fixtures.fonts.options.map((font) => ({ value: font, label: font }))}
    >
      <SelectTrigger aria-label={fixtures.fonts.label} className="w-[320px]">
        <SelectValue placeholder={fixtures.fonts.placeholder} />
      </SelectTrigger>
      <SelectPopup alignItemWithTrigger={false}>
        {fixtures.fonts.options.map((font) => (
          <SelectItem key={font} value={font}>
            {font}
          </SelectItem>
        ))}
      </SelectPopup>
    </Select>
  );
}

function PlainTrigger({
  size,
  disabled = false,
  invalid = false,
  placeholder = false,
}: {
  size?: "sm" | "lg";
  disabled?: boolean;
  invalid?: boolean;
  placeholder?: boolean;
}) {
  return (
    <Select
      defaultValue={placeholder ? null : "word"}
      disabled={disabled}
      items={flatFormats.map(({ value, label }) => ({ value, label }))}
    >
      <SelectTrigger
        aria-invalid={invalid ? "true" : undefined}
        aria-label={fixtures.formats.label}
        className={size === "sm" ? "w-[240px]" : size === "lg" ? "w-[360px]" : "w-[320px]"}
        size={size}
      >
        <SelectValue
          data-placeholder={placeholder ? "" : undefined}
          placeholder={placeholder ? fixtures.formats.placeholder : undefined}
        />
      </SelectTrigger>
    </Select>
  );
}

function renderState(state: StateId): React.ReactElement {
  switch (state) {
    case "trigger-default":
      return <PlainTrigger />;
    case "trigger-hover":
    case "trigger-pressed":
    case "trigger-focus":
      return <PlainTrigger />;
    case "trigger-disabled":
      return <PlainTrigger disabled />;
    case "trigger-invalid":
      return <PlainTrigger invalid />;
    case "trigger-placeholder":
      return <PlainTrigger placeholder />;
    case "trigger-sm":
      return <PlainTrigger size="sm" />;
    case "trigger-lg":
      return <PlainTrigger size="lg" />;
    case "open":
      return <FormatSelect open />;
    case "highlighted":
      return <FormatSelect open />;
    case "checked":
      return <FormatSelect defaultValue="pdf" open />;
    case "disabled-item":
      return <FormatSelect open />;
    case "scroll":
    case "scroll-bottom":
      return <FontSelect open />;
    case "keyboard":
    case "typeahead":
      return <FormatSelect />;
    case "grouped":
      return <FormatSelect defaultValue="md" open />;
    case "item-aligned":
      return <FormatSelect defaultValue="pdf" open alignItemWithTrigger />;
    case "popper":
      return <FormatSelect defaultValue="pdf" open />;
    case "placeholder-open":
      return <FormatSelect defaultValue={null} open />;
    case "select-button":
      return (
        <SelectButton aria-label={fixtures.formats.label} className="w-[320px]">
          {fixtures.formats.value}
        </SelectButton>
      );
    default:
      return <PlainTrigger />;
  }
}

function stateIdFromQuery(): StateId {
  const value = new URLSearchParams(window.location.search).get("state") ?? "open";
  return (STATE_IDS as readonly string[]).includes(value) ? (value as StateId) : "open";
}

export function SelectStudy(): React.ReactElement {
  const [state] = React.useState<StateId>(stateIdFromQuery);

  React.useEffect(() => {
    document.documentElement.dataset.studyReady = "true";
  }, [state]);

  return (
    <main className="study-surface" data-study-state={state}>
      <section className="study-stage" data-study-stage>
        {renderState(state)}
      </section>
    </main>
  );
}

export { flatFormats, formatGroups };
