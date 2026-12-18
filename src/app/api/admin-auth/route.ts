import { NextRequest, NextResponse } from "next/server";
import { isAdminPassword } from "@/lib/adminAuth";

export async function POST(req: NextRequest) {
  const { password } = await req.json();
  return NextResponse.json({ ok: isAdminPassword(password) });
}
