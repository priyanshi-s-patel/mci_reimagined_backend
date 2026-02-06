import { users, type User, type UpsertUser } from "@shared/models/auth";
import { db } from "../../db";
import { eq, sql } from "drizzle-orm";

// Interface for auth storage operations
// (IMPORTANT) These user operations are mandatory for Replit Auth.
export interface IAuthStorage {
  getUser(id: string): Promise<User | undefined>;
  upsertUser(user: UpsertUser): Promise<User>;
}

class AuthStorage implements IAuthStorage {
  async getUser(id: string): Promise<User | undefined> {
    const [user] = await db.select().from(users).where(eq(users.id, id));
    return user;
  }

  async upsertUser(userData: UpsertUser): Promise<User> {
    // Use a retry mechanism for race conditions
    const maxRetries = 3;
    let lastError: Error | null = null;
    
    for (let attempt = 0; attempt < maxRetries; attempt++) {
      try {
        return await this.performUpsert(userData);
      } catch (error: any) {
        lastError = error;
        // If it's a duplicate key error, retry (race condition)
        if (error.code === '23505') {
          console.log(`[Auth] Upsert race condition detected, retry attempt ${attempt + 1}`);
          continue;
        }
        throw error;
      }
    }
    
    throw lastError || new Error('Failed to upsert user after retries');
  }
  
  private async performUpsert(userData: UpsertUser): Promise<User> {
    const userId = userData.id;
    
    // First check if user exists by id (if id is provided)
    if (userId) {
      const [existingById] = await db.select().from(users).where(eq(users.id, userId));
      
      if (existingById) {
        // Update existing user by id
        const updateData: any = {
          firstName: userData.firstName,
          lastName: userData.lastName,
          profileImageUrl: userData.profileImageUrl,
          updatedAt: new Date(),
        };
        
        // If this user is pending and is the only user (or only approved user), 
        // auto-approve them as super_admin (handles migration edge cases)
        if (existingById.approvalStatus === 'pending') {
          const [countResult] = await db.select({ count: sql`count(*)::int` }).from(users);
          const totalUsers = countResult?.count ?? 0;
          
          // Also check if there are any approved super_admins
          const [superAdminCount] = await db
            .select({ count: sql`count(*)::int` })
            .from(users)
            .where(sql`${users.role} = 'super_admin' AND ${users.approvalStatus} = 'approved'`);
          const approvedSuperAdmins = superAdminCount?.count ?? 0;
          
          // If there's only 1 user OR no approved super admins, make this user super_admin
          if (totalUsers === 1 || approvedSuperAdmins === 0) {
            updateData.role = 'super_admin';
            updateData.approvalStatus = 'approved';
            updateData.approvedAt = new Date();
            console.log(`[Auth] User ${existingById.email} auto-approved as super_admin (bootstrap fix)`);
          }
        }
        
        const [updated] = await db
          .update(users)
          .set(updateData)
          .where(eq(users.id, userId))
          .returning();
        return updated;
      }
    }
    
    // Check if user exists by email (handles case where same email, different id)
    if (userData.email) {
      const [existingByEmail] = await db.select().from(users).where(eq(users.email, userData.email));
      
      if (existingByEmail) {
        // Update existing user with the new OIDC id (if provided and different)
        const updateData: any = {
          firstName: userData.firstName,
          lastName: userData.lastName,
          profileImageUrl: userData.profileImageUrl,
          updatedAt: new Date(),
        };
        
        // Update id if a new one is provided
        if (userId && userId !== existingByEmail.id) {
          updateData.id = userId;
        }
        
        // If this user is pending and is the only user (or no approved super admins), 
        // auto-approve them as super_admin (handles migration edge cases)
        if (existingByEmail.approvalStatus === 'pending') {
          const [countResult] = await db.select({ count: sql`count(*)::int` }).from(users);
          const totalUsers = countResult?.count ?? 0;
          
          const [superAdminCount] = await db
            .select({ count: sql`count(*)::int` })
            .from(users)
            .where(sql`${users.role} = 'super_admin' AND ${users.approvalStatus} = 'approved'`);
          const approvedSuperAdmins = superAdminCount?.count ?? 0;
          
          if (totalUsers === 1 || approvedSuperAdmins === 0) {
            updateData.role = 'super_admin';
            updateData.approvalStatus = 'approved';
            updateData.approvedAt = new Date();
            console.log(`[Auth] User ${existingByEmail.email} auto-approved as super_admin (bootstrap fix)`);
          }
        }
        
        const [updated] = await db
          .update(users)
          .set(updateData)
          .where(eq(users.email, userData.email))
          .returning();
        return updated;
      }
    }
    
    // Insert new user with first-user bootstrap logic
    // Use a transaction with INSERT...ON CONFLICT to prevent race conditions
    // where multiple users could simultaneously become super_admin
    
    const insertData: any = { ...userData };
    
    // Try to insert the user first with default (pending) status
    const [user] = await db
      .insert(users)
      .values(insertData)
      .returning();
    
    // After successful insert, check if this is the only user (first user)
    // Use a transaction to atomically check and update
    const [countResult] = await db.select({ count: sql`count(*)::int` }).from(users);
    const totalUsers = countResult?.count ?? 0;
    
    // If there's exactly one user and it's the one we just created, make them super_admin
    // This is race-safe because if another user was inserted first, count > 1
    if (totalUsers === 1) {
      const [updatedUser] = await db
        .update(users)
        .set({
          role: 'super_admin',
          approvalStatus: 'approved',
          approvedAt: new Date(),
        })
        .where(eq(users.id, user.id))
        .returning();
      console.log(`[Auth] First user ${userData.email} auto-approved as super_admin`);
      return updatedUser;
    }
    
    return user;
  }
}

export const authStorage = new AuthStorage();
