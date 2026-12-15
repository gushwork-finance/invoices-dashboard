import { NextResponse } from "next/server";
import { readCustomerMetadata, readOnboardingInitialSubs, exportTrackersToSheets, readOnboardingStatuses , readPlanChangesTracker } from "@/lib/sheets";
import { getOutstandingWithClassification } from "@/lib/stripe";

export const dynamic = "force-dynamic";

// Writes every tracker tab (classified from live Stripe data) to the export sheet.
export async function POST() {
  try {
    const [metaMap, initialSubMap] = await Promise.all([readCustomerMetadata(), readOnboardingInitialSubs()]);
    const customers = await getOutstandingWithClassification(metaMap, initialSubMap, new Set<string>(), await readOnboardingStatuses(), await readPlanChangesTracker());
    const result = await exportTrackersToSheets(customers);
    return NextResponse.json(result);
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : "Unknown error";
    console.error("[/api/trackers/export]", message);
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
