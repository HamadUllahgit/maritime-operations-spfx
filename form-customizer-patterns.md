# SPFx Form Customizer Patterns

Patterns for building custom SharePoint list forms with SPFx.

## Basic Form Customizer Structure

```
/src
  /extensions
    /myFormCustomizer
      MyFormCustomizer.ts           → Entry point
      MyFormCustomizer.manifest.json
      /components
        FormContainer.tsx           → Main form component
        FormFields.tsx              → Field rendering
        FormActions.tsx             → Save/Cancel buttons
      /services
        ListService.ts              → Data operations
        ValidationService.ts        → Business rules
      /models
        IFormItem.ts                → TypeScript interfaces
      /hooks
        useFormData.ts              → Custom hooks
```

---

## Pattern 1: Form Data Hook

Centralize form state and operations.

```typescript
// hooks/useFormData.ts
import { useState, useEffect, useCallback } from "react";
import { sp } from "@pnp/sp";

interface IUseFormDataResult<T> {
  data: T | null;
  loading: boolean;
  saving: boolean;
  error: string | null;
  updateField: (field: keyof T, value: any) => void;
  save: () => Promise<boolean>;
}

export const useFormData = <T extends { Id?: number }>(
  listName: string,
  itemId: number | null
): IUseFormDataResult<T> => {
  const [data, setData] = useState<T | null>(null);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);

  // Load existing item or initialize new
  useEffect(() => {
    const load = async () => {
      setLoading(true);
      try {
        if (itemId) {
          const item = await sp.web.lists
            .getByTitle(listName)
            .items
            .getById(itemId)();
          setData(item as T);
        } else {
          // Initialize with defaults for new item
          setData({} as T);
        }
      } catch (err) {
        setError("Failed to load item");
      }
      setLoading(false);
    };
    load();
  }, [listName, itemId]);

  // Update single field
  const updateField = useCallback((field: keyof T, value: any) => {
    setData((prev) => (prev ? { ...prev, [field]: value } : null));
  }, []);

  // Save item
  const save = useCallback(async (): Promise<boolean> => {
    if (!data) return false;
    
    setSaving(true);
    setError(null);
    
    try {
      if (data.Id) {
        await sp.web.lists
          .getByTitle(listName)
          .items
          .getById(data.Id)
          .update(data);
      } else {
        await sp.web.lists
          .getByTitle(listName)
          .items
          .add(data);
      }
      setSaving(false);
      return true;
    } catch (err) {
      setError("Failed to save");
      setSaving(false);
      return false;
    }
  }, [data, listName]);

  return { data, loading, saving, error, updateField, save };
};
```

### Usage

```tsx
const EnquiryForm: React.FC<IEnquiryFormProps> = ({ itemId, onClose }) => {
  const { data, loading, saving, error, updateField, save } = 
    useFormData<IEnquiry>("Enquiries", itemId);

  const handleSave = async () => {
    const success = await save();
    if (success) onClose();
  };

  if (loading) return <Spinner />;

  return (
    <div className="form">
      <TextField
        label="Client Name"
        value={data?.ClientName || ""}
        onChange={(_, val) => updateField("ClientName", val)}
      />
      
      <PrimaryButton onClick={handleSave} disabled={saving}>
        {saving ? "Saving..." : "Save"}
      </PrimaryButton>
      
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
    </div>
  );
};
```

---

## Pattern 2: Field Validation

Validate before save with clear error messages.

```typescript
// services/ValidationService.ts

export interface IValidationError {
  field: string;
  message: string;
}

export interface IValidationResult {
  isValid: boolean;
  errors: IValidationError[];
}

export class ValidationService {
  static validateEnquiry(data: IEnquiry): IValidationResult {
    const errors: IValidationError[] = [];

    // Required fields
    if (!data.ClientName?.trim()) {
      errors.push({ field: "ClientName", message: "Client name is required" });
    }

    if (!data.ShipId) {
      errors.push({ field: "ShipId", message: "Please select a vessel" });
    }

    // Conditional validation
    if (data.Status === "Quote Created" && !data.QuoteAmount) {
      errors.push({ field: "QuoteAmount", message: "Quote amount required when status is Quote Created" });
    }

    // Business rules
    if (data.QuoteAmount && data.QuoteAmount < 0) {
      errors.push({ field: "QuoteAmount", message: "Quote amount cannot be negative" });
    }

    return {
      isValid: errors.length === 0,
      errors
    };
  }
}
```

### Display Validation Errors

```tsx
const FormWithValidation: React.FC = () => {
  const [errors, setErrors] = useState<IValidationError[]>([]);
  
  const getFieldError = (fieldName: string): string | undefined => {
    return errors.find(e => e.field === fieldName)?.message;
  };

  const handleSave = async () => {
    const validation = ValidationService.validateEnquiry(data);
    
    if (!validation.isValid) {
      setErrors(validation.errors);
      return;
    }
    
    setErrors([]);
    await save();
  };

  return (
    <div>
      <TextField
        label="Client Name"
        value={data.ClientName}
        onChange={(_, val) => updateField("ClientName", val)}
        errorMessage={getFieldError("ClientName")}
      />
      
      <TextField
        label="Quote Amount"
        type="number"
        value={data.QuoteAmount?.toString() || ""}
        onChange={(_, val) => updateField("QuoteAmount", parseFloat(val || "0"))}
        errorMessage={getFieldError("QuoteAmount")}
      />
    </div>
  );
};
```

---

## Pattern 3: Conditional Field Visibility

Show/hide fields based on form state.

```tsx
const ConditionalForm: React.FC<{ data: IEnquiry; updateField: Function }> = ({ 
  data, 
  updateField 
}) => {
  return (
    <div>
      <Dropdown
        label="Status"
        selectedKey={data.Status}
        options={[
          { key: "Pending", text: "Pending Offer" },
          { key: "QuoteCreated", text: "Quote Created" },
          { key: "Sent", text: "Offer Sent" },
          { key: "Won", text: "Won" },
          { key: "Lost", text: "Lost" }
        ]}
        onChange={(_, opt) => updateField("Status", opt?.key)}
      />

      {/* Only show quote fields when relevant */}
      {["QuoteCreated", "Sent", "Won"].includes(data.Status) && (
        <>
          <TextField
            label="Quote Amount"
            type="number"
            prefix="$"
            value={data.QuoteAmount?.toString() || ""}
            onChange={(_, val) => updateField("QuoteAmount", parseFloat(val || "0"))}
          />
          
          <DatePicker
            label="Quote Date"
            value={data.QuoteDate ? new Date(data.QuoteDate) : undefined}
            onSelectDate={(date) => updateField("QuoteDate", date?.toISOString())}
          />
        </>
      )}

      {/* Only show loss reason when lost */}
      {data.Status === "Lost" && (
        <TextField
          label="Reason for Loss"
          multiline
          rows={3}
          value={data.LossReason || ""}
          onChange={(_, val) => updateField("LossReason", val)}
        />
      )}

      {/* Only show PM assignment when won */}
      {data.Status === "Won" && (
        <PeoplePicker
          label="Assigned Project Manager"
          selectedUsers={data.ProjectManager ? [data.ProjectManager] : []}
          onChange={(users) => updateField("ProjectManager", users[0])}
        />
      )}
    </div>
  );
};
```

---

## Pattern 4: Status Workflow Control

Only allow valid status transitions.

```typescript
// services/WorkflowService.ts

const VALID_TRANSITIONS: Record<string, string[]> = {
  "": ["Pending"],                           // New item can only be Pending
  "Pending": ["QuoteCreated", "Lost"],       // Can create quote or abandon
  "QuoteCreated": ["Sent", "Lost"],          // Can send or abandon
  "Sent": ["Won", "Lost"],                   // Can win or lose
  "Won": [],                                 // Terminal state
  "Lost": []                                 // Terminal state
};

export class WorkflowService {
  static getValidNextStatuses(currentStatus: string): string[] {
    return VALID_TRANSITIONS[currentStatus || ""] || [];
  }

  static canTransition(from: string, to: string): boolean {
    const validNext = this.getValidNextStatuses(from);
    return validNext.includes(to);
  }
}
```

### Dropdown with Valid Options Only

```tsx
const StatusDropdown: React.FC<{
  currentStatus: string;
  onChange: (status: string) => void;
}> = ({ currentStatus, onChange }) => {
  const validStatuses = WorkflowService.getValidNextStatuses(currentStatus);
  
  // Include current status in options (so it shows as selected)
  const options = [
    { key: currentStatus, text: currentStatus, disabled: true },
    ...validStatuses.map(s => ({ key: s, text: s }))
  ];

  return (
    <Dropdown
      label="Status"
      selectedKey={currentStatus}
      options={options}
      onChange={(_, opt) => {
        if (opt && WorkflowService.canTransition(currentStatus, opt.key as string)) {
          onChange(opt.key as string);
        }
      }}
    />
  );
};
```

---

## Pattern 5: Form Customizer Entry Point

Wire it all together in the SPFx extension.

```typescript
// MyFormCustomizer.ts
import { BaseFormCustomizer } from "@microsoft/sp-listview-extensibility";
import * as React from "react";
import * as ReactDOM from "react-dom";
import { FormContainer } from "./components/FormContainer";

export default class MyFormCustomizer extends BaseFormCustomizer<{}> {
  public onInit(): Promise<void> {
    // Initialize PnP JS
    return super.onInit().then(() => {
      sp.setup({ spfxContext: this.context });
    });
  }

  public render(): void {
    const element = React.createElement(FormContainer, {
      context: this.context,
      displayMode: this.displayMode,
      itemId: this.context.itemId,
      onSave: this._onSave.bind(this),
      onClose: this._onClose.bind(this)
    });

    ReactDOM.render(element, this.domElement);
  }

  public onDispose(): void {
    ReactDOM.unmountComponentAtNode(this.domElement);
  }

  private _onSave(): void {
    this.formSaved();
  }

  private _onClose(): void {
    this.formClosed();
  }
}
```

---

## Quick Reference

| Pattern | Use When |
|---------|----------|
| Form Data Hook | Every form (centralized state) |
| Field Validation | Before any save operation |
| Conditional Visibility | Fields depend on other field values |
| Status Workflow | Enforcing business process |
| Async Lookup | Lookup to list with 5000+ items |
