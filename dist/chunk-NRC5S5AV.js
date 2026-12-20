import { text, textArea, textInput, field, invalid, numberInput, listBox } from './chunk-WF4LZ3FD.js';
import { showDialog } from './chunk-HTFW6GJW.js';

// src/xlsx/dialogs/prompts.ts
function confirmDialog(ctx, props) {
  return showDialog(ctx, {
    name: "confirm",
    heading: props.heading,
    body: text(ctx, props.message, "xve-message", props.vars),
    okLabel: props.okLabel ?? "OK",
    submit: () => true
  });
}
function textPrompt(ctx, props) {
  let input = props.multiline ? textArea(ctx, props.value, 4) : textInput(ctx, props.value), body = [field(ctx, props.label, input)];
  return props.note && body.push(text(ctx, props.note)), showDialog(ctx, {
    name: props.name,
    heading: props.heading,
    body,
    opened: () => {
      input.focus(), input.select();
    },
    submit: () => {
      let value = input.value, problem = props.validate?.(value);
      return problem ? invalid(ctx, input, problem) : (props.apply(value), value);
    }
  });
}
function numberPrompt(ctx, props) {
  let input = numberInput(ctx, props.value, props.min, props.max, props.step ?? 1);
  return input.type = "text", input.inputMode = "decimal", showDialog(ctx, {
    name: props.name,
    heading: props.heading,
    body: field(ctx, props.label, input),
    opened: () => {
      input.focus(), input.select();
    },
    submit: () => {
      let value = Number(input.value.trim().replace(",", "."));
      return !input.value.trim() || !Number.isFinite(value) || value < props.min || value > props.max ? invalid(ctx, input, "Enter a number between {min} and {max}.", {
        min: props.min,
        max: props.max
      }) : (props.apply(value), value);
    }
  });
}
function pickDialog(ctx, props) {
  let confirm, list = listBox(ctx, props.label, void 0, () => confirm?.());
  list.setItems(props.items);
  let first = props.items[0];
  return first && list.select(first[0]), showDialog(
    ctx,
    {
      name: props.name,
      heading: props.heading,
      body: [text(ctx, props.label, "xve-field-label"), list.element],
      okLabel: props.okLabel ?? "OK",
      opened: () => list.element.focus(),
      submit: () => {
        let value = list.value();
        if (value !== void 0)
          return props.apply(value), value;
      }
    },
    (open) => {
      confirm = () => open.element.querySelector(".xve-btn-primary")?.click();
    }
  );
}

export { confirmDialog, numberPrompt, pickDialog, textPrompt };
